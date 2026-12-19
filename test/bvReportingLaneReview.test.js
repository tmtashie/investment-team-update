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
