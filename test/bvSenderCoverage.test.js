const test=require("node:test");
const assert=require("node:assert/strict");
const {buildBvPortfolioRecords,buildBvSenderCoverage}=require("../services/bvBriefSnapshotService");
const now=new Date("2026-12-16T13:00:00Z");
const record=(company,entity,contactEmail,overrides={})=>({id:company+entity,company,entity,contactEmail,assetType:"Private Investment",status:"Approved",createdAt:"2026-12-01T12:00:00Z",reportUpdates:[],...overrides});
const group=rows=>buildBvPortfolioRecords(rows,{positionKey:x=>x.company.trim().toLowerCase()+"|"+x.entity,normalizeEntity:x=>x});
test("sender coverage reflects only latest scoped private positions and both existing allowlist rules",()=>{
  const records=group([
    record("Alpha","Beaman Ventures","UPDATES@FUND.EXAMPLE"),
    record("Beta","Lee Beaman","partner@other.example",{status:"funded"}),
    record("Gamma","Lee Beaman","new@fund.example"),
    record("Gamma","Lee Beaman","updates@fund.example",{createdAt:"2026-11-01T12:00:00Z"}),
    record("Delta","Beaman Ventures",""),
    record("Delta","Beaman Ventures","updates@fund.example",{createdAt:"2026-11-01T12:00:00Z"}),
    record("Epsilon","Lee Beaman","person@fund.example, second@fund.example"),
    record("Public","Lee Beaman","private-public@example.test",{assetType:"Public Stock"}),
    record("IRA","Lee Beaman IRA","private-ira@example.test"),
    record("Watch","Beaman Ventures","watch@example.test",{isWatchlistOnly:true}),
    record("Exited","Beaman Ventures","exited@example.test",{status:"Exited"})
  ]);
  const coverage=buildBvSenderCoverage(records,{allowedSenders:" updates@fund.example, partner@OTHER.example, hidden@fund.example, updates@fund.example ",allowedDomains:" FUND.EXAMPLE "},now);
  assert.equal(coverage.total,5);
  assert.equal(coverage.approvedSenderCount,3);
  assert.equal(coverage.domainRuleConfigured,true);
  assert.deepEqual(coverage.counts,{"approved-contact":1,"not-approved":1,"domain-blocked":1,"missing-contact":2});
  const byName=Object.fromEntries(coverage.rows.map(row=>[row.company,row]));
  assert.equal(byName.Alpha.contactEmail,"updates@fund.example");
  assert.equal(byName.Gamma.contactEmail,"new@fund.example");
  assert.equal(byName.Delta.contactEmail,"");
  assert.equal(byName.Epsilon.contactEmail,"");
  assert.doesNotMatch(JSON.stringify(coverage),/hidden@|private-public@|private-ira@|watch@|exited@/);
});
test("domain-only configuration never claims explicit sender approval",()=>{
  const records=group([record("Alpha","Beaman Ventures","updates@fund.example")]);
  const coverage=buildBvSenderCoverage(records,{allowedSenders:"",allowedDomains:"fund.example"},now);
  assert.equal(coverage.counts["approved-contact"],0);
  assert.equal(coverage.counts["not-approved"],1);
  assert.equal(coverage.approvedSenderCount,0);
});
test("same company in separate entities remains separate and empty scope is explicit",()=>{
  const records=group([record("Alpha","Beaman Ventures","updates@fund.example"),record("Alpha","Lee Beaman","other@fund.example")]);
  const coverage=buildBvSenderCoverage(records,{allowedSenders:"updates@fund.example"},now);
  assert.equal(coverage.total,2);
  assert.equal(coverage.counts["approved-contact"],1);
  assert.equal(coverage.counts["not-approved"],1);
  assert.equal(buildBvSenderCoverage([],{allowedSenders:"updates@fund.example"},now).total,0);
});

test("expansion review deduplicates addresses, prioritizes reporting gaps and excludes domain-held candidates",()=>{
  const records=group([
    record("A","Beaman Ventures","Shared@fund.example",{reportUpdates:[]}),
    record("B","Lee Beaman","shared@fund.example",{reportUpdates:[{date:"2026-01-01"}]}),
    record("C","Lee Beaman","recent@fund.example",{reportUpdates:[{date:"2026-12-01"}]}),
    record("D","Beaman Ventures","older@fund.example",{reportUpdates:[{date:"2026-01-01"}]}),
    record("E","Beaman Ventures","held@other.example"),
    record("F","Lee Beaman","already@fund.example"),
    record("G","Lee Beaman","")
  ]);
  const result=buildBvSenderCoverage(records,{allowedSenders:"already@fund.example",allowedDomains:"fund.example"},now);
  assert.equal(result.expansionReview.candidateCount,3);
  assert.equal(result.expansionReview.domainHeldCount,1);
  assert.deepEqual(result.expansionReview.candidates.map(x=>x.email),["shared@fund.example","older@fund.example","recent@fund.example"]);
  const shared=result.expansionReview.candidates[0];
  assert.equal(shared.missing,1);
  assert.equal(shared.older,1);
  assert.equal(shared.recent,0);
  assert.deepEqual(shared.positions.map(x=>x.entity),["Beaman Ventures","Lee Beaman"]);
  assert.equal(shared.positions[1].lastReportDate,"2026-01-01");
  assert.doesNotMatch(JSON.stringify(result.expansionReview),/held@|already@/);
});
test("no candidate address is approved merely by appearing in the review",()=>{
  const result=buildBvSenderCoverage(group([record("A","Beaman Ventures","candidate@fund.example")]),{},now);
  assert.equal(result.expansionReview.candidateCount,1);
  assert.equal(result.counts["not-approved"],1);
  assert.equal(result.counts["approved-contact"],0);
});

test("internal domains and subdomains are held out of the review without changing existing approval status",()=>{
  const records=group([
    record("A","Beaman Ventures","staff@beamanventures.com"),
    record("B","Lee Beaman","reports@sub.beamanventures.com"),
    record("C","Lee Beaman","approved@beamanventures.com"),
    record("D","Lee Beaman","external@fund.example")
  ]);
  const result=buildBvSenderCoverage(records,{allowedSenders:"approved@beamanventures.com",houseDomains:" BEAMANVENTURES.COM "},now);
  assert.equal(result.expansionReview.internalHeldCount,2);
  assert.equal(result.expansionReview.candidateCount,1);
  assert.equal(result.expansionReview.candidates[0].email,"external@fund.example");
  assert.equal(result.counts["approved-contact"],1);
  assert.equal(result.counts["not-approved"],3);
  assert.equal(result.rows.find(x=>x.company==="A").internalContact,true);
  assert.equal(result.rows.find(x=>x.company==="D").internalContact,false);
});
