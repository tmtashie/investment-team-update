"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const {buildBvPortfolioCoverage,buildBvPendingEvidenceReview,buildBvFollowUpQueue,buildBvRecoveryWorklist,bvReportingReviewLane}=require("../public/aiUpdateSafety");
const now=new Date("2026-12-19T20:00:00Z");
const holding=(id,company,entity="Beaman Ventures",reports=[])=>({
 latest:{id,company,entity,status:"Active",assetType:"Fund"},reportUpdates:reports
});
function fixture(){
 const bv=holding("bv","Shared Issuer"),lee=holding("lee","Shared Issuer","Lee Beaman"),
   direct=holding("direct","Direct Fund"),advisor=holding("advisor","Advisor Fund"),
   noRoute=holding("noroute","Missing Route"),held=holding("loan","Tyne House Properties"),
   recent=holding("recent","Recent Fund","Lee Beaman",[{date:"2026-12-01"}]);
 const records=[bv,lee,direct,advisor,noRoute,held,recent];
 const coverage=buildBvPortfolioCoverage(records,now);
 const evidence=buildBvPendingEvidenceReview(coverage,records,[{
   id:"pending",investmentId:"bv",investment:{id:"bv",company:bv.latest.company,entity:bv.latest.entity},
   entityId:bv.latest.entity,proposalType:"investment-update",status:"pending",sourceDate:"2026-12-12"
 }]);
 const followUp=buildBvFollowUpQueue(coverage,[
   {id:"a",company:"Shared Issuer",entity:"Lee Beaman",title:"Request report",status:"Open"},
   {id:"b",company:"Missing Route",entity:"Beaman Ventures",title:"Request financial statements",status:"Open"},
   {id:"c",company:"Shared Issuer",entity:"Beaman Ventures",title:"Request quarterly update",status:"Open"}
 ],now);
 const routing={"Direct Fund":"configured-route","Advisor Fund":"shared-advisor-only","Shared Issuer":"no-known-route",
   "Missing Route":"no-known-route","Tyne House Properties":"configured-route","Recent Fund":"configured-route"};
 const audit={day:coverage.day,total:coverage.rows.length,source:"latest-saved-contact",rows:coverage.rows.map(r=>({
   company:r.company,entity:r.entity,positionStatus:r.status,lastReportDate:r.date,reportCoverage:r.coverage,
   reportingReviewLane:bvReportingReviewLane(r),routingStatus:routing[r.company],
   contactEmail:"secret@example.invalid",scopedSenderCount:1
 }))};
 return {coverage,evidence,followUp,audit};
}
const build=f=>buildBvRecoveryWorklist(f.coverage,f.evidence,f.followUp,f.audit);
test("each ordinary gap appears once; exact owner pending precedence and existing task are independent",()=>{
 const f=fixture(),before=JSON.stringify(f),r=build(f);
 assert.equal(r.ordinaryGapCount,5);
 assert.equal(r.separateReviewCount,1);
 assert.deepEqual(r.groups.map(g=>[g.id,g.count]),[["pending",1],["configured",1],["shared",1],["contact",2]]);
 assert.deepEqual(r.groups[0].rows.map(row=>[row.company,row.entity,row.pendingCount,row.route,row.hasReportTask]),
   [["Shared Issuer","Beaman Ventures",1,"no-known-route",true]]);
 assert.equal(r.groups[3].rows.find(row=>row.entity==="Lee Beaman").hasReportTask,true);
 assert.equal(r.groups[3].rows.find(row=>row.company==="Missing Route").hasReportTask,true);
 assert.equal(JSON.stringify(f),before);
 assert.doesNotMatch(JSON.stringify(r),/secret@example|scopedSenderCount|"id":"bv"|Tyne House|Recent Fund|Request financial/);
});
test("missing, stale, partial, duplicate or contradictory snapshots return unavailable, not zero",()=>{
 for(const mutate of [
   f=>f.evidence=null,f=>f.followUp=null,f=>f.audit=null,
   f=>f.audit.day="2026-12-18",f=>f.followUp.day="2026-12-18",
   f=>f.audit.rows.pop(),f=>f.audit.rows.push({...f.audit.rows[0]}),
   f=>f.audit.rows[0].entity="Unscoped Entity",f=>f.audit.rows[0].lastReportDate="2026-09-01",
   f=>f.audit.rows[0].reportCoverage="recent",f=>f.audit.rows[0].positionStatus="Funded",
   f=>f.audit.rows[0].routingStatus="unknown",f=>f.audit.rows[0].reportingReviewLane="loan-statement-review",
   f=>f.followUp.gaps.pop(),f=>f.followUp.gaps[0].hasReportTask="false",
   f=>f.evidence.rows[0].company="Unrelated",f=>f.evidence.rows[0].pendingCount=0,
   f=>f.evidence.linkedGapCount=99,f=>f.evidence.withoutLinkedCount=99
 ]){const f=fixture();mutate(f);assert.equal(build(f),null);}
});
test("valid empty scope is a zero-count worklist, not missing data",()=>{
 const coverage=buildBvPortfolioCoverage([],now),evidence=buildBvPendingEvidenceReview(coverage,[],[]),
 followUp=buildBvFollowUpQueue(coverage,[],now);
 const result=buildBvRecoveryWorklist(coverage,evidence,followUp,{day:coverage.day,source:"latest-saved-contact",total:0,rows:[]});
 assert.equal(result.ordinaryGapCount,0);assert.equal(result.groups.length,4);
 assert.ok(result.groups.every(g=>g.count===0));
});
test("Master Editor route audit uses current scoped snapshots and exposes no new action",()=>{
 const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
 const section=app.slice(app.indexOf("function renderBvPortfolioCoverage"),app.indexOf("function bvTaskScopeKey"));
 assert.match(section,/if \(!current\(\)\) return;/);
 assert.match(section,/buildBvRecoveryWorklist\(visible,getBvPendingEvidenceReview\(visible\),getBvFollowUpQueue\(visible\),data\)/);
 assert.match(section,/Consolidated recovery worklist unavailable/);
 assert.match(section,/No task, email, proposal or sender setting is changed/);
});
