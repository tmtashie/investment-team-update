const test=require("node:test");
const assert=require("node:assert/strict");
const {buildBvSenderCoverage}=require("../services/bvBriefSnapshotService");
const {bvReportingReviewLane,buildBvSenderExpansionPacket}=require("../public/aiUpdateSafety");
const now=new Date("2026-12-19T18:00:00Z");
const record=(company,contactEmail,entity="Beaman Ventures")=>({
 latest:{id:company+entity,company,entity,contactEmail,assetType:"Private Investment",status:"Active"},
 reportUpdates:[]
});
test("known legacy public, physical asset and loan names are review hints, not record reclassifications",()=>{
 const cases=[
  ["Public Square","public-security-review"],["1500 Demonbruen Parcel","parcel-statement-review"],
  ["Gold","custody-statement-review"],["Tyne House Properties","loan-statement-review"],
  ["Huseyin Ustunkaya","loan-statement-review"],["Gold Mining Ventures","private-report-review"],
  ["Public Square Growth Fund","private-report-review"],["Red Hen","private-report-review"]
 ];
 for(const [company,want] of cases)assert.equal(bvReportingReviewLane({company}),want);
 const records=cases.map(([name],i)=>record(name,"address"+i+"@example.test"));
 const previous=JSON.stringify(records);
 const audit=buildBvSenderCoverage(records,{allowedSenders:"approved@example.test"},now);
 assert.equal(audit.total,8); // no silent reclassification
 assert.equal(audit.expansionReview.reportingLaneHeldCount,5);
 assert.equal(audit.expansionReview.candidateCount,3);
 assert.equal(JSON.stringify(records),previous);
});
test("shared address linked to a held asset cannot be copied into private sender batch",()=>{
 const shared="shared@example.test",good="good@example.test";
 const records=[record("Public Square",shared,"Lee Beaman"),record("Example Co",shared),record("Another Co",good)];
 const audit=buildBvSenderCoverage(records,{allowedSenders:"approved@example.test"},now);
 assert.equal(audit.expansionReview.candidateCount,1);
 assert.equal(audit.expansionReview.candidates[0].email,good);
 assert.equal(buildBvSenderExpansionPacket(audit,[shared]).ready,false);
 assert.equal(buildBvSenderExpansionPacket(audit,[good]).ready,true);
 // Corrupt/stale client candidate lists cannot override classification.
 audit.expansionReview.candidates.push({email:shared});
 assert.equal(buildBvSenderExpansionPacket(audit,[shared]).ready,false);
});

const {buildBvPortfolioCoverage,buildBvReportingReviewQueue,buildBvFollowUpQueue,buildBvConsolidatedBrief,formatBvConsolidatedBriefText}=require("../public/aiUpdateSafety");
test("read-only reporting lanes account for every position and owner without changing the saved coverage denominator",()=>{
 const records=[record("Public Square","a@example.test"),record("Public Square","a@example.test","Lee Beaman"),
  record("Gold","b@example.test","Lee Beaman"),record("Tyne House Properties","c@example.test"),record("1500 Demonbruen Parcel","d@example.test","Lee Beaman"),
  record("Example Fund","e@example.test"),record("Red Hen","f@example.test","Lee Beaman")];
 records[2].reportUpdates=[{date:"2026-12-01"}];records[5].reportUpdates=[{date:"2026-11-01"}];
 const saved=JSON.stringify(records),coverage=buildBvPortfolioCoverage(records,now),before=JSON.stringify(coverage);
 const review=buildBvReportingReviewQueue(coverage);
 assert.equal(review.count,7);assert.equal(review.privateCount,2);assert.equal(review.privateGaps,1);assert.equal(review.classificationCount,5);
 assert.equal(review.lanes.reduce((n,l)=>n+l.count,0),coverage.rows.length);
 assert.equal(review.lanes.reduce((n,l)=>n+l.recent,0),coverage.recent);
 assert.equal(review.lanes.find(l=>l.id==="public-security-review").count,2);
 assert.equal(review.lanes.find(l=>l.id==="custody-statement-review").recent,1);
 assert.equal(JSON.stringify(records),saved);assert.equal(JSON.stringify(coverage),before);
 assert.equal(buildBvReportingReviewQueue(null),null);
 assert.equal(buildBvReportingReviewQueue({rows:[]}).count,0);
});
test("shared brief preserves saved counts and existing tasks but does not imply outreach for statement and classification reviews",()=>{
 const coverage=buildBvPortfolioCoverage([record("Public Square","a@example.test"),record("Example Fund","b@example.test"),record("Example Fund","c@example.test","Lee Beaman")],now);
 const tasks=[{id:"existing",company:"Public Square",entity:"Beaman Ventures",status:"Open",title:"Review report",dueDate:"2026-12-01"},
 {id:"other-owner",company:"Example Fund",entity:"Lee Beaman",status:"Open",title:"Review report",dueDate:"2026-12-01"}];
 const followUp=buildBvFollowUpQueue(coverage,tasks,now),before=JSON.stringify(followUp);
 const brief=buildBvConsolidatedBrief({proposals:[],coverage,followUp},now);
 assert.equal(brief.coverageSummary.count,3);assert.equal(brief.coverageSummary.reportingReview.classificationCount,1);
 assert.equal(brief.taskSummary.open,2);assert.equal(brief.taskSummary.gapCount,3);assert.equal(brief.taskSummary.privateGapCount,2);
 assert.equal(brief.taskSummary.classificationGapCount,1);assert.equal(brief.taskSummary.privateUntrackedGaps,1);
 assert.deepEqual(brief.taskSummary.privateGapExamples.map(x=>[x.company,x.entity]),[["Example Fund","Beaman Ventures"]]);
 assert.equal(JSON.stringify(followUp),before);
 const message=formatBvConsolidatedBriefText(brief);
 assert.match(message,/saved classifications unchanged/);assert.match(message,/2 ordinary private-report gaps, 1 separate statement or classification gaps/);
 assert.match(message,/Review report — Public Square \/ Beaman Ventures/);
 assert.doesNotMatch(message,/a@example.test|b@example.test|c@example.test/);
});
test("client draft guard checks fresh classification as well as matching entity and absence of an existing report task",()=>{
 const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
 const section=app.slice(app.indexOf("function renderBvFollowUp("),app.indexOf("function renderAiUpdateInbox("));
 assert.match(section,/ordinaryGaps=queue\.gaps\.filter\(privateGap\)/);
 assert.match(section,/separateGaps\.map\(row=>/);
 assert.match(section,/gapButton\.dataset\.bvGapEntity && !row\.hasReportTask && getAiUpdateSafety\(\)\.bvReportingReviewLane\(row\)==="private-report-review"/);
 assert.match(section,/Existing tasks remain visible above/);
});
