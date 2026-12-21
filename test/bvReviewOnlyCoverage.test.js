"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const {buildBvSenderCoverage}=require("../services/bvBriefSnapshotService");
const {buildBvPortfolioCoverage,buildBvPendingEvidenceReview,buildBvFollowUpQueue,buildBvRecoveryWorklist}=require("../public/aiUpdateSafety");
const now=new Date("2026-12-20T12:00:00Z"),review="review@example.test",auto="auto@example.test";
const holding=(id,company,entity,contactEmail)=>({latest:{id,company,entity,status:"Active",assetType:"Fund",contactEmail},reportUpdates:[]});
const owner="Beaman Ventures",other="Lee Beaman",subject="Example Q3 2026 report";
const config={allowedSenders:[review,auto].join(","),senderInvestmentScopes:JSON.stringify({[review]:["h1"]}),reportReviewSubjects:JSON.stringify({[review]:[subject]})};
const records=[holding("h1","Example Fund",owner,review),holding("h2","Example Fund",other,review),holding("h3","Auto Fund",owner,auto)];
const row=(audit,id)=>audit.rows.find(r=>r.company===records[id].latest.company&&r.entity===records[id].latest.entity);
test("review-only route counts exact holding identity, never an automatic or sibling route",()=>{
 const audit=buildBvSenderCoverage(records,config,now);
 assert.equal(audit.approvedSenderCount,2);assert.equal(audit.automaticSenderCount,1);assert.equal(audit.reportReviewSenderCount,1);
 assert.deepEqual(audit.routingCounts,{"configured-route":1,"report-review-only":1,"shared-advisor-only":0,"no-known-route":1});
 assert.equal(row(audit,0).routingStatus,"report-review-only");assert.equal(row(audit,0).reviewOnlySenderCount,1);
 assert.equal(row(audit,0).scopedSenderCount,0);assert.equal(row(audit,0).contactPolicy,"review-only-this-holding");
 assert.equal(row(audit,1).routingStatus,"no-known-route");assert.equal(row(audit,1).reviewOnlySenderCount,0);
 assert.equal(row(audit,1).contactPolicy,"review-only-elsewhere");assert.equal(row(audit,2).routingStatus,"configured-route");
 assert.doesNotMatch(JSON.stringify(audit),/Example Q3 2026 report|"h[123]"/);
});
test("stale or conflicting scope fails closed; simultaneous auto and review scopes retain separate counts",()=>{
 const stale=buildBvSenderCoverage(records,{...config,senderInvestmentScopes:JSON.stringify({[review]:["replaced-id"]})},now);
 assert.equal(row(stale,0).routingStatus,"no-known-route");
 const both=buildBvSenderCoverage(records,{...config,senderInvestmentScopes:JSON.stringify({[review]:["h1"],[auto]:["h1"]})},now);
 assert.equal(row(both,0).routingStatus,"configured-route");assert.equal(row(both,0).scopedSenderCount,1);assert.equal(row(both,0).reviewOnlySenderCount,1);
 for(const bad of [{allowedSenders:auto},{senderInvestmentScopes:JSON.stringify({[review]:["h1","h2"]})},{sharedAdvisorSenders:review},{allowedDomains:"different.example"}])
  assert.throws(()=>buildBvSenderCoverage(records,{...config,...bad},now));
});
test("a configured review-only path is not a redundant sender-expansion recommendation",()=>{
 const alternate=[holding("h1","Example Fund",owner,"alternate@example.test")];
 const audit=buildBvSenderCoverage(alternate,config,now);
 assert.equal(audit.rows[0].routingStatus,"report-review-only");
 assert.equal(audit.expansionReview.candidates.length,0);
});
test("recovery worklist preserves pending-first priority and keeps manual inspection separate",()=>{
 const coverage=buildBvPortfolioCoverage(records,now),followUp=buildBvFollowUpQueue(coverage,[],now),audit=buildBvSenderCoverage(records,config,now);
 const make=proposals=>buildBvRecoveryWorklist(coverage,buildBvPendingEvidenceReview(coverage,records,proposals),followUp,audit);
 const worklist=make([]);
 assert.deepEqual(worklist.groups.map(g=>[g.id,g.count]),[["pending",0],["configured",1],["review-only",1],["shared",0],["contact",1]]);
 assert.equal(worklist.groups.find(g=>g.id==="review-only").rows[0].entity,owner);
 const pending=make([{id:"p1",investmentId:"h1",investment:{id:"h1",company:"Example Fund",entity:owner},entityId:owner,proposalType:"investment-update",status:"pending",sourceDate:"2026-12-12"}]);
 assert.equal(pending.groups[0].count,1);
 assert.equal(pending.groups.find(g=>g.id==="review-only").count,0);
 assert.doesNotMatch(JSON.stringify(pending),/review@example|auto@example|Example Q3 2026 report|"h[123]"/);
 row(audit,0).reviewOnlySenderCount=0;assert.equal(make([]),null);
});
