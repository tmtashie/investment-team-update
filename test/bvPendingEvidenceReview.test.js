const test=require("node:test"),assert=require("node:assert/strict");
const {buildBvPortfolioCoverage,buildBvPendingEvidenceReview,buildBvFollowUpQueue,buildBvConsolidatedBrief,formatBvConsolidatedBriefText}=require("../public/aiUpdateSafety");
const now=new Date("2026-12-19T20:00:00Z");
const record=(id,company,entity="Beaman Ventures",changes={})=>({latest:{id,company,entity,assetType:"Fund",status:"Active",...changes},reportUpdates:[]});
const linked=(id,r,changes={})=>({id,investmentId:r.latest.id,investment:{id:r.latest.id,company:r.latest.company,entity:r.latest.entity},entityId:r.latest.entity,
 proposalType:"investment-update",status:"pending",sourceDate:"2026-12-02",matchResult:{status:"matched"},subject:"Quarterly report 2026",...changes});
const historical=(r,period="Q3 2026")=>({sourceType:"Historical quarterly PDF",opportunityId:"historical-report-"+"a".repeat(24),
 extractedData:{historicalReport:{company:r.latest.company,entity:r.latest.entity,period,previewFingerprint:"b".repeat(64),passages:["Unverified excerpt"]}},proposedChanges:[]});
test("only current exact owner and holding links count; pending updates never become dated reports",()=>{
 const bv=record("one","Example Fund"),lee=record("two","Example Fund","Lee Beaman"),loan=record("loan","Tyne House Properties"),recent=record("recent","Recent Fund");
 recent.reportUpdates=[{date:"2026-11-30"}];
 const records=[bv,lee,loan,recent],coverage=buildBvPortfolioCoverage(records,now);
 const proposals=[linked("a",bv,historical(bv)),linked("b",bv,{sourceDate:"2026-11-02"}),linked("c",lee),linked("d",loan),linked("e",recent)];
 const before=JSON.stringify({records,coverage,proposals});
 const result=buildBvPendingEvidenceReview(coverage,records,proposals);
 assert.equal(result.ordinaryGapCount,2);assert.equal(result.linkedGapCount,2);assert.equal(result.withoutLinkedCount,0);assert.equal(result.pendingCount,3);
 assert.deepEqual(result.rows.map(r=>[r.entity,r.pendingCount,r.controlledPeriods]),[["Beaman Ventures",2,["Q3 2026"]],["Lee Beaman",1,[]]]);
 assert.equal(result.rows[0].latestSourceDate,"2026-12-02");
 assert.equal(coverage.missing,3);assert.equal(coverage.recent,1);
 assert.equal(JSON.stringify({records,coverage,proposals}),before);
 assert.doesNotMatch(JSON.stringify(result),/Unverified excerpt|historical-report-|previewFingerprint|Quarterly report|investmentId/);
});
test("ambiguous, previous record, unmatched owner, opportunity, future, invalid and duplicate records fail closed",()=>{
 const bv=record("new","Example Fund"),lee=record("lee","Example Fund","Lee Beaman"),sameName=record("conflict","Example Fund");
 const other=record("other","Other Fund"),records=[bv,lee,sameName,other],coverage=buildBvPortfolioCoverage(records,now);
 const older=record("former","Other Fund");
 const proposals=[
 linked("x",bv),linked("y",sameName),linked("z",older),
 linked("wrongowner",lee,{entityId:"Beaman Ventures"}),
 linked("wrongname",other,{investment:{id:"other",company:"Different Fund",entity:"Beaman Ventures"}}),
 linked("newdeal",other,{proposalType:"new-deal"}),linked("future",other,{sourceDate:"2027-01-01"}),
 linked("bad",other,{sourceDate:"nonsense"}),linked("approved",other,{status:"approved"}),
 linked("duplicate",other),linked("duplicate",other),linked("ambiguous",other,{matchResult:{status:"ambiguous"}}),
 linked("superseded",other,{supersededByProposalIds:["another"]}),linked("incomplete",other,{investment:null})
 ];
 const result=buildBvPendingEvidenceReview(coverage,records,proposals);
 assert.equal(result.ordinaryGapCount,3);assert.equal(result.linkedGapCount,0);assert.equal(result.withoutLinkedCount,3);
 assert.equal(buildBvPendingEvidenceReview(coverage,records,null),null);
 assert.equal(buildBvPendingEvidenceReview(null,records,proposals),null);
});
test("generic subject is not a verified period and malformed controlled format cannot supply one",()=>{
 const r=record("r","Fund"),records=[r],coverage=buildBvPortfolioCoverage(records,now);
 const valid=historical(r),malformed=historical(r,"Q5 2026");
 const result=buildBvPendingEvidenceReview(coverage,records,[
 linked("generic",r),linked("bad",r,malformed),linked("future-period",r,historical(r,"Q4 2026")),linked("bad-marker",r,{...valid,opportunityId:"ordinary-report"}),
 linked("changed",r,{...valid,proposedChanges:[{field:"ownership"}]}),
 linked("wrong",r,{...valid,extractedData:{historicalReport:{...valid.extractedData.historicalReport,entity:"Lee Beaman"}}})
 ]);
 assert.equal(result.pendingCount,6);assert.deepEqual(result.rows[0].controlledPeriods,[]);
});
test("decision documents stay in separate pending review, never evidence toward an ordinary report gap",()=>{
 const r=record("r","Example Fund","Lee Beaman"),other=record("other","Ordinary Fund"),records=[r,other],coverage=buildBvPortfolioCoverage(records,now);
 const proposals=[linked("consent",r,{subject:"Class B Shareholder Consent - Important"}),linked("vote",r,{documents:[{name:"Proxy_Voting_Instructions.pdf"}]}),linked("report",other)];
 const before=JSON.stringify(proposals),result=buildBvPendingEvidenceReview(coverage,records,proposals);
 assert.equal(result.ordinaryGapCount,2);assert.equal(result.linkedGapCount,1);assert.equal(result.pendingCount,1);assert.equal(result.withoutLinkedCount,1);
 assert.equal(result.rows[0].company,"Ordinary Fund");
 const brief=buildBvConsolidatedBrief({coverage,records,proposals},now);
 assert.equal(brief.pipelineReview.decisionReview.count,2);assert.equal(brief.pendingEvidence.linkedGapCount,1);assert.equal(JSON.stringify(proposals),before);
});
test("shared daily brief keeps aggregate report counts and tasks unchanged and limits pending evidence to safe summary",()=>{
 const r=record("one","Example Fund"),records=[r],coverage=buildBvPortfolioCoverage(records,now);
 const followUp=buildBvFollowUpQueue(coverage,[],now);
 const proposal=linked("p",r,historical(r));
 const brief=buildBvConsolidatedBrief({coverage,records,proposals:[proposal],followUp},now);
 assert.equal(brief.coverageSummary.missing,1);assert.equal(brief.taskSummary.gapCount,1);
 assert.equal(brief.pendingEvidence.linkedGapCount,1);
 const text=formatBvConsolidatedBriefText(brief);
 assert.match(text,/PENDING EVIDENCE FOR ORDINARY REPORT GAPS/);
 assert.match(text,/1 of 1 ordinary report-gap positions have 1 exact-linked pending updates/);
 assert.match(text,/Pending updates are not approved reporting/);
 assert.match(text,/controlled historical review period\(s\): Q3 2026/);
 assert.equal(buildBvConsolidatedBrief({coverage,proposals:[proposal],followUp},now).pendingEvidence,null);
});
test("authorized server/client views share the same helper; stale client proposal loads are unavailable",()=>{
 const fs=require("node:fs"),path=require("node:path");
 const app=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8"),
 server=fs.readFileSync(path.join(__dirname,"../services/bvBriefSnapshotService.js"),"utf8");
 assert.match(server,/records = buildBvPortfolioRecords\(filterInvestments\(investments,user\)/);
 assert.match(server,/proposals:authorizedProposals,coverage,records,followUp/);
 assert.match(app,/records: getBvCoverageRecords\(\), followUp/);
 assert.match(app,/bvBriefLoadedFor!==bvTaskScopeKey\(\)\|\|typeof safety.buildBvPendingEvidenceReview/);
 assert.match(app,/none counts as an approved report/);
 assert.match(app,/edit && !row.hasReportTask && evidence && !bvGapHasLinkedEvidence\(evidence,row\)/);
 assert.match(app,/if \(!gap\|\|!evidence\|\|bvGapHasLinkedEvidence\(evidence,gap\)\) return/);
});
