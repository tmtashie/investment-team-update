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

test("consumer email providers are held for separate review but current inbound approval remains unchanged",()=>{
  const records=group([record("A","Beaman Ventures","person@gmail.com"),record("B","Lee Beaman","person@icloud.com"),record("C","Lee Beaman","approved@yahoo.com"),record("D","Lee Beaman","reports@fund.example")]);
  const result=buildBvSenderCoverage(records,{allowedSenders:"approved@yahoo.com"},now);
  assert.equal(result.expansionReview.consumerHeldCount,2);
  assert.deepEqual(result.expansionReview.candidates.map(x=>x.email),["reports@fund.example"]);
  assert.equal(result.counts["approved-contact"],1);
  assert.equal(result.counts["not-approved"],3);
});
const {buildBvSenderExpansionPacket}=require("../public/aiUpdateSafety");
test("pilot packet uses actual eligible unique contacts and projects saved contact matches without approval",()=>{
  const rows=group([record("A","Beaman Ventures","approved@fund.example"),record("B","Lee Beaman","shared@fund.example"),record("C","Beaman Ventures","shared@fund.example",{reportUpdates:[{date:"2026-01-01"}]}),record("D","Beaman Ventures","person@gmail.com"),record("E","Lee Beaman","")]);
  const result=buildBvSenderCoverage(rows,{allowedSenders:"approved@fund.example,unlinked@fund.example"},now);
  const packet=buildBvSenderExpansionPacket(result,["SHARED@fund.example","shared@fund.example"]);
  assert.equal(packet.ready,true);
  assert.deepEqual(packet.emails,["shared@fund.example"]);
  assert.equal(packet.currentSenders,2);
  assert.equal(packet.projectedSenders,3);
  assert.equal(packet.currentMatches,1);
  assert.equal(packet.projectedMatches,3);
  assert.equal(packet.linkedCount,2);
  assert.equal(packet.sharedCount,1);
  assert.equal(packet.missing,1);
  assert.equal(packet.older,1);
  assert.match(packet.text,/review only/);
  assert.match(packet.text,/verify all linked positions/);
  assert.doesNotMatch(packet.text,/unlinked@|person@gmail|approved@fund/);
  assert.equal(result.counts["approved-contact"],1);
  assert.equal(buildBvSenderExpansionPacket(result,["person@gmail.com"]).ready,false);
  assert.equal(buildBvSenderExpansionPacket(result,["approved@fund.example"]).ready,false);
  assert.equal(buildBvSenderExpansionPacket(result,["unknown@fund.example"]).ready,false);
  assert.equal(buildBvSenderExpansionPacket(result,[]).ready,false);
});
test("pilot packet fails closed on unrestricted or stale scopes and batches larger than ten",()=>{
  const records=group(Array.from({length:11},(_,i)=>record("Company "+i,"Beaman Ventures","sender"+i+"@fund.example")));
  const audit=buildBvSenderCoverage(records,{allowedSenders:"existing@fund.example"},now);
  const emails=audit.expansionReview.candidates.map(x=>x.email);
  assert.equal(buildBvSenderExpansionPacket(audit,emails).ready,false);
  assert.equal(buildBvSenderExpansionPacket({...audit,approvedSenderCount:0},emails.slice(0,1)).ready,false);
  const changed={...audit,rows:audit.rows.map(row=>row.contactEmail===emails[0]?{...row,domainPermitted:false}:row)};
  assert.equal(buildBvSenderExpansionPacket(changed,emails.slice(0,1)).ready,false);
  assert.equal(buildBvSenderExpansionPacket(audit,emails.slice(0,10)).ready,true);
});

test("holding routing is separate from an exact mailbox approval and never crosses entities",()=>{
  const records=group([
    record("Sling Shot Coffee","Beaman Ventures","billy-new@coffee.example",{id:"coffee-bv"}),
    record("Sling Shot Coffee","Lee Beaman","billy-new@coffee.example",{id:"coffee-lee"}),
    record("Shared A","Beaman Ventures","advisor@fund.example",{id:"shared-a"}),
    record("Shared B","Lee Beaman","advisor@fund.example",{id:"shared-b"}),
    record("Approved contact","Lee Beaman","reports@fund.example",{id:"direct"}),
    record("Alternate only","Lee Beaman","",{id:"alternate"})
  ]);
  const result=buildBvSenderCoverage(records,{
    allowedSenders:"billy-new@coffee.example,billy-previous@coffee.example,advisor@fund.example,reports@fund.example,private-source@fund.example",
    senderInvestmentScopes:JSON.stringify({"billy-new@coffee.example":["coffee-bv"],"billy-previous@coffee.example":["coffee-bv"],"private-source@fund.example":["alternate"]}),
    sharedAdvisorSenders:"advisor@fund.example"
  },now);
  assert.deepEqual(result.routingCounts,{"configured-route":3,"report-review-only":0,"shared-advisor-only":2,"no-known-route":1});
  const by=(company,entity)=>result.rows.find(row=>row.company===company && row.entity===entity);
  const bv=by("Sling Shot Coffee","Beaman Ventures"),lee=by("Sling Shot Coffee","Lee Beaman");
  assert.equal(bv.contactPolicy,"restricted-to-this-holding");
  assert.equal(bv.scopedSenderCount,2);
  assert.equal(lee.status,"approved-contact");
  assert.equal(lee.contactPolicy,"restricted-elsewhere");
  assert.equal(lee.scopedSenderCount,0);
  assert.equal(lee.routingStatus,"no-known-route");
  assert.equal(by("Shared A","Beaman Ventures").contactPolicy,"shared-advisor");
  assert.equal(by("Shared B","Lee Beaman").routingStatus,"shared-advisor-only");
  assert.equal(by("Alternate only","Lee Beaman").status,"missing-contact");
  assert.equal(by("Alternate only","Lee Beaman").routingStatus,"configured-route");
  assert.doesNotMatch(JSON.stringify(result),/billy-previous@|private-source@|coffee-bv|coffee-lee/);
});

test("dormant, domain-blocked, and stale-ID restrictions do not produce a known route",()=>{
  const records=group([
    record("Old ID","Beaman Ventures","reports@fund.example",{id:"outdated-record",createdAt:"2026-11-01T12:00:00Z"}),
    record("Old ID","Beaman Ventures","reports@fund.example",{id:"current-record"}),
    record("Domain blocked","Lee Beaman","no@other.example",{id:"domain"}),
    record("Dormant","Lee Beaman","waiting@fund.example",{id:"dormant"}),
    record("Dormant Advisor","Beaman Ventures","shared@fund.example",{id:"advisor"}),
    record("Visible candidate","Beaman Ventures","candidate@fund.example",{id:"candidate"})
  ]);
  const result=buildBvSenderCoverage(records,{
    allowedSenders:"reports@fund.example,no@other.example",allowedDomains:"fund.example",
    sharedAdvisorSenders:"shared@fund.example",
    senderInvestmentScopes:JSON.stringify({"reports@fund.example":["outdated-record"],"no@other.example":["domain"],"waiting@fund.example":["dormant"]})
  },now);
  assert.deepEqual(result.routingCounts,{"configured-route":0,"report-review-only":0,"shared-advisor-only":0,"no-known-route":5});
  assert.equal(result.rows.find(row=>row.company==="Old ID").contactPolicy,"restricted-elsewhere");
  assert.equal(result.rows.find(row=>row.company==="Domain blocked").status,"domain-blocked");
  assert.equal(result.expansionReview.policyHeldCount,2);
  assert.deepEqual(result.expansionReview.candidates.map(row=>row.email),["candidate@fund.example"]);
  const spoofed={...result,expansionReview:{...result.expansionReview,candidates:[{email:"waiting@fund.example"}]}};
  assert.equal(buildBvSenderExpansionPacket(spoofed,["waiting@fund.example"]).ready,false);
});

test("the audit fails closed when policies are malformed or overlap",()=>{
  assert.throws(()=>buildBvSenderCoverage([],{senderInvestmentScopes:"{"},now),/valid JSON/);
  assert.throws(()=>buildBvSenderCoverage([],{
    senderInvestmentScopes:'{"advisor@fund.example":["one"]}',sharedAdvisorSenders:"advisor@fund.example"
  },now),/Conflicting sender policies/);
});

test("public stock reporting follows saved asset types, not names or ticker hints",()=>{
  const {buildBvPublicStockReporting,buildBvPortfolioCoverage}=require("../public/aiUpdateSafety");
  const active=record("ExampleSquare","Beaman Ventures","",{assetType:"Public Stock",status:"Active",ticker:" exq ",exchange:"NYSE",notes:"unrelated private notes"});
  const privateShares=record("Example Square","Beaman Ventures","owner@fund.example",{ticker:"EXQ"});
  const otherEntity=record("Example Square","Lee Beaman","",{assetType:"Public Stock",status:"Active",ticker:"EXQ"});
  const facts=buildBvPublicStockReporting([
    active,privateShares,otherEntity,
    record("Not public","Beaman Ventures","",{assetType:"Private Stock",ticker:"ABC"}),
    record("Other entity","Lee Beaman IRA","",{assetType:"Public Stock"}),
    record("Watch","Beaman Ventures","",{assetType:"Public Stock",isWatchlistOnly:true}),
    record("Sold","Lee Beaman","",{assetType:"Public Stock",status:"Exited"}),
    record("Blank","Lee Beaman","",{assetType:"Public Stock",ticker:"<invalid>"})
  ]);
  assert.equal(facts.length,3);
  assert.deepEqual(facts.find(row=>row.company==="ExampleSquare"),{
    company:"ExampleSquare",entity:"Beaman Ventures",status:"Active",ticker:"EXQ",exchange:"NYSE",similarPrivateRecord:true
  });
  assert.equal(facts.find(row=>row.company==="Example Square").similarPrivateRecord,false);
  assert.equal(facts.find(row=>row.company==="Blank").ticker,"");
  assert.equal(privateShares.assetType,"Private Investment");
  assert.equal(active.assetType,"Public Stock");
  assert.doesNotMatch(JSON.stringify(facts),/owner@|unrelated private notes|Other entity|Not public|<invalid>/);
  assert.equal(buildBvPortfolioCoverage(group([active,privateShares,otherEntity]),now).rows[0].company,"Example Square");
  assert.deepEqual(buildBvPublicStockReporting(null),[]);
});

test("PublicSquare stock watchlist and quick-add share the OTC common-stock preset",()=>{
  const {readFileSync}=require("node:fs");
  const {join}=require("node:path");
  const {runInNewContext}=require("node:vm");
  const app=readFileSync(join(__dirname,"../public/app.js"),"utf8");
  const presets=app.match(/const PUBLIC_SQUARE_STOCK_PRESET = Object\.freeze\(\{[\s\S]*?\n\}\);[\s\S]*?const PUBLIC_STOCK_PRESETS = \[[\s\S]*?\n\];/);
  const click=app.match(/addListener\(addPublicSquareStockButton, "click", \(\) => \{[\s\S]*?\n\}\);/);
  assert.ok(presets && click);
  const capture={};
  const observed=runInNewContext(presets[0]+"\n"+click[0]+
    "\n({watch:PUBLIC_STOCK_PRESETS.find(row=>row.ticker==='PSQH'), quick:capture.added})",{
      capture,addPublicSquareStockButton:{},addListener:(element,event,handler)=>handler(),
      prefillStockPosition:row=>{capture.added=row;}
    });
  assert.ok(observed.watch);
  assert.equal(observed.quick,observed.watch);
  assert.equal(observed.watch.exchange,"OTC");
  assert.equal(observed.watch.assetType,"Public Stock");
  assert.equal(observed.watch.ticker,"PSQH");
  assert.match(observed.watch.notes,/Class A common stock/);
  assert.match(observed.watch.notes,/does not cover warrants/);
  assert.doesNotMatch(app,/ticker:\s*"PSQH"\s*,\s*exchange:\s*"NYSE"/);
});

test("PSQ issuer reference works without a classified holding and shares no account data",()=>{
  const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
  const code=app.match(/function createPsqIssuerLookup\(\) \{[\s\S]*?\n\}/)[0];
  const document={createElement:tag=>({tag,append(...children){this.children=children;}})};
  const [link,note]=require("node:vm").runInNewContext(code+"\ncreatePsqIssuerLookup()",{document}).children;
  assert.equal(link.tag,"a");
  assert.equal(link.href,"https://www.sec.gov/edgar/browse/?CIK=1847064");
  assert.equal(link.rel,"noopener noreferrer");
  assert.match(note,/Issuer reference only/);
  assert.match(app,/bvPublicStockReportingContent.append\(createPsqIssuerLookup\(\)\);\s*if \(!rows.length\)/);
});
