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
