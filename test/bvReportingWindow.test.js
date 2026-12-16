const test=require("node:test");
const assert=require("node:assert/strict");
const {buildBvRecentProposalActivity,buildBvConsolidatedBrief,buildBvPortfolioCoverage,buildBvFollowUpQueue,formatBvConsolidatedBriefText}=require("../public/aiUpdateSafety");

const pending=(id,createdAt)=>({id,status:"pending",createdAt,subject:id});
const decision=(id,status,reviewedAt)=>({id,status,reviewedAt,subject:id});
test("morning activity includes yesterday afternoon and overnight from the previous 7 AM Central cutoff",()=>{
  const now=new Date("2026-12-16T13:05:00Z");
  const rows=[
    pending("before","2026-12-15T12:59:59Z"),
    pending("cutoff","2026-12-15T13:00:00Z"),
    pending("afternoon","2026-12-15T21:00:00Z"),
    pending("overnight","2026-12-16T07:00:00Z"),
    pending("after-midnight","2026-12-16T13:05:00Z"),
    pending("future","2026-12-16T13:06:00Z"),
    pending("date-only","2026-12-15"),
    pending("invalid",""),
    decision("prior-approval","approved","2026-12-15T20:30:00Z"),
    decision("recent-approval","approved","2026-12-16T08:00:00Z"),
    decision("old-approval","approved","2026-12-15T12:59:59Z"),
    decision("future-approval","approved","2026-12-16T14:00:00Z"),
    decision("unconfirmed-approval","approved","2026-12-15"),
    decision("dismissed","rejected","2026-12-15T23:00:00Z"),
    decision("dismissed-before","rejected","2026-12-15T12:59:00Z"),
    decision("superseded","superseded","2026-12-16T10:00:00Z")
  ];
  const a=buildBvRecentProposalActivity(rows,now);
  assert.equal(a.startDay,"2026-12-15");
  assert.deepEqual(a.newPending.map(x=>x.id),["after-midnight","overnight","afternoon","cutoff"]);
  assert.deepEqual(new Set(a.otherPending.map(x=>x.id)),new Set(["before","future","date-only","invalid"]));
  assert.deepEqual(a.approved.map(x=>x.id),["recent-approval","prior-approval"]);
  assert.equal(a.dismissedCount,1);
  const coverage=buildBvPortfolioCoverage([],now), followUp=buildBvFollowUpQueue(coverage,[],now);
  const brief=buildBvConsolidatedBrief({proposals:rows,coverage,followUp},now);
  assert.equal(brief.ready,true);
  assert.equal(brief.proposalSummary.reportingWindow.newPending.count,4);
  assert.equal(brief.proposalSummary.reportingWindow.otherPending.count,4);
  assert.equal(brief.proposalSummary.reportingWindow.approved.count,2);
  const text=formatBvConsolidatedBriefText(brief);
  assert.match(text,/Reporting window: since 2026-12-15 at 7 AM Central/);
  assert.match(text,/Newly staged in the reporting window \(pending\) \(4\)/);
  assert.match(text,/Approved in the reporting window \(recorded decisions\) \(2\)/);
  assert.match(text,/prior-approval/);
  assert.match(text,/1 dismissed in the reporting window/);
  assert.doesNotMatch(text,/old-approval|future-approval|unconfirmed-approval|dismissed-before/);
});
test("Central 7 AM cutoff handles both daylight-saving transitions and offsets",()=>{
  for(const [now,before,at,day] of [
    ["2026-03-08T12:00:00Z","2026-03-07T12:59:59Z","2026-03-07T07:00:00-06:00","2026-03-07"],
    ["2026-11-01T13:00:00Z","2026-10-31T11:59:59Z","2026-10-31T07:00:00-05:00","2026-10-31"]
  ]) {
    const result=buildBvRecentProposalActivity([pending("before",before),pending("at",at)],new Date(now));
    assert.equal(result.startDay,day);
    assert.deepEqual(result.newPending.map(x=>x.id),["at"]);
    assert.deepEqual(result.otherPending.map(x=>x.id),["before"]);
  }
});
test("manual previews before 7 AM still include overnight and earlier-day activity",()=>{
  const now=new Date("2026-12-16T09:00:00Z");
  const result=buildBvRecentProposalActivity([pending("yesterday","2026-12-15T17:00:00Z"),pending("overnight","2026-12-16T08:00:00Z")],now);
  assert.deepEqual(result.newPending.map(x=>x.id),["overnight","yesterday"]);
  assert.equal(buildBvRecentProposalActivity([],new Date("invalid")),null);
});
