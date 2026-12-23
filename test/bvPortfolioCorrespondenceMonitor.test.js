"use strict";
const test=require("node:test"), assert=require("node:assert/strict");
const fs=require("node:fs"), os=require("node:os"), path=require("node:path");
const {createPortfolioCorrespondenceEvidenceStore,createScheduledPortfolioCorrespondence,RETENTION_DAYS,MAX_ROWS}=require("../services/portfolioCorrespondenceMonitorService");
const {buildWatchIndex}=require("../services/portfolioCorrespondenceReviewService");
const {createAiEmailPollingService}=require("../services/aiEmailPollingService");
const {createIntakeCoordinator,createInternalEmailMonitor}=require("../services/internalEmailMonitorService");
const user={email:"tyler@beamanventures.com",role:"master-editor"};
const start="2026-12-21T06:00:00Z", stamp="2026-12-21T16:00:00Z";
const holding=(company,entity="Beaman Ventures",contactEmail="",extra={})=>({id:company+entity,company,entity,assetType:"Private Investment",status:"Active",createdAt:"2026-12-01T12:00:00Z",contactEmail,...extra});
const msg=(id,subject,sender="new@example.test",extra={})=>({id:"graph-"+id,internetMessageId:"<"+id+"@example.test>",receivedDateTime:stamp,subject,sender,body:"",bodyContentType:"text",...extra});
const fixture=t=>{
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),"bv-correspondence-"));t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const file=path.join(dir,"review.json");let current=new Date("2026-12-22T18:00:00Z");
  const now=()=>current;
  const rows=[holding("Acme Fund","Beaman Ventures","known@example.test; second@example.test"),
    holding("Acme Fund","Lee Beaman","other@example.test"),
    holding("River Ventures","Lee Beaman",""),
    holding("Elm Capital","Lee Beaman","staff@office.test"),
    holding("Acme Fund","Beaman Ventures","old@example.test",{id:"older",createdAt:"2026-10-01T00:00:00Z"})];
  const build=()=>createPortfolioCorrespondenceEvidenceStore({file,now});
  const make=(fetchPage,evidenceStore=build())=>createScheduledPortfolioCorrespondence({fetchPage,readInvestments:()=>rows,evidenceStore,now,houseDomains:"office.test"});
  return {dir,file,rows,now,build,make,advance:ms=>current=new Date(current.getTime()+ms)};
};
test("monitor retains only investment-related cues, observes saved senders, and never assigns a unique owner",async t=>{
  const f=fixture(t);
  const messages=[
    msg("a","Acme Fund quarterly report","new@example.test",{body:"PRIVATE_BODY",attachments:[{name:"SECRET_ATTACHMENT"}],webLink:"https://example.test/PRIVATE_LINK"}),
    msg("b","Checking in","known@example.test"),
    msg("c","River Ventures investor update","unknown@example.test"),
    msg("d","Lunch?","staff@office.test"),
    msg("e","Morning Executive Brief - Monday","second@example.test",{body:"Acme Fund report"}),
    msg("f","Quarterly report","old@example.test"),
    msg("g","Acme Fund shareholder consent","new@example.test",{body:"Potential impersonation"})
  ];
  const service=f.make(async()=>({messages,scannedMessages:messages.length,continuationCursor:"next"}));
  const out=await service.scan({user,since:start});
  assert.deepEqual(out,{checked:7,processed:4,skipped:3,failed:0,proposalsCreated:0,continuationCursor:"next"});
  const feed=service.snapshot(user);
  assert.equal(feed.retainedCount,4);assert.equal(feed.uniqueSavedContacts,5);assert.equal(feed.observedSavedContacts,4);
  assert.equal(feed.missingCurrentContact,1);
  assert.equal(feed.rows.find(r=>r.subject==="Acme Fund quarterly report").candidateCount,2);
  assert.equal(feed.rows.find(r=>r.subject==="River Ventures investor update").candidates[0].contact,"not-saved-for-position");
  assert.equal(feed.rows.find(r=>r.subject==="Quarterly report").candidates[0].contact,"historical-saved");
  assert.equal(feed.rows.find(r=>r.subject==="Acme Fund shareholder consent").decisionDocument,true);
  assert.equal(feed.rows.find(r=>r.subject==="Acme Fund shareholder consent").identityWarning,true);
  assert.ok(!feed.rows.some(r=>r.subject==="Checking in"||r.subject==="Lunch?"||r.subject.includes("Executive Brief")));
  const contact=feed.contacts.find(r=>r.company==="Acme Fund"&&r.entity==="Beaman Ventures");
  assert.equal(contact.current.find(c=>c.email==="known@example.test").lastSeenAt,new Date(stamp).toISOString());
  assert.equal(contact.historical[0].lastSeenAt,new Date(stamp).toISOString());
  const persisted=fs.readFileSync(f.file,"utf8");
  assert.doesNotMatch(persisted,/PRIVATE_BODY|SECRET_ATTACHMENT|PRIVATE_LINK|graph-a|<a@example|internetMessageId|bodyPreview/);
  assert.doesNotMatch(JSON.stringify(feed),/"key":|PRIVATE_BODY|SECRET_ATTACHMENT|PRIVATE_LINK|graph-a|<a@example/);
  assert.equal(fs.statSync(f.file).mode&0o777,0o600);
});
test("durable replay is idempotent after restart and non-candidate contact observations only advance",async t=>{
  const f=fixture(t);
  const a=msg("a","Acme Fund quarterly report","known@example.test");
  const b=msg("b","Checking in","known@example.test",{receivedDateTime:"2026-12-21T18:00:00Z"});
  const first=f.make(async()=>({messages:[a],scannedMessages:1}));
  assert.equal((await first.scan({user,since:start})).processed,1);
  const restart=f.make(async()=>({messages:[a,b,a],scannedMessages:3}));
  assert.equal((await restart.scan({user,since:start})).processed,0);
  const feed=restart.snapshot(user);
  assert.equal(feed.retainedCount,1);
  const latest=feed.contacts.find(c=>c.company==="Acme Fund"&&c.entity==="Beaman Ventures").current.find(c=>c.email==="known@example.test");
  assert.equal(latest.lastSeenAt,"2026-12-21T18:00:00.000Z");
  const repeated=f.make(async()=>({messages:[a],scannedMessages:1}));
  await repeated.scan({user,since:start});
  assert.equal(repeated.snapshot(user).contacts[0].current.find(c=>c.email==="known@example.test").lastSeenAt,latest.lastSeenAt);
});
test("wrong reviewer and invalid checkpoint fail before reads or persistence",async t=>{
  const f=fixture(t);let reads=0;
  const service=createScheduledPortfolioCorrespondence({readInvestments:()=>{reads++;return f.rows;},
    fetchPage:async()=>{reads++;return {messages:[],scannedMessages:0};},evidenceStore:f.build(),now:f.now});
  for(const wrong of [{...user,email:"another@example.test"},{...user,role:"editor"}]){
    await assert.rejects(service.scan({user:wrong,since:start}),{statusCode:403});
    assert.throws(()=>service.snapshot(wrong),{statusCode:403});
  }
  await assert.rejects(service.scan({user,since:"invalid"}),{statusCode:400});
  assert.equal(reads,0);assert.equal(fs.existsSync(f.file),false);
});
test("foreign dates, repeated cursors and malformed provider pages fail closed without evidence writes",async t=>{
  const f=fixture(t);
  for(const page of [
    {messages:[msg("a","Acme Fund report","known@example.test",{receivedDateTime:"2026-12-20T06:00:00Z"})],scannedMessages:1},
    {messages:[msg("a","Acme Fund report","known@example.test",{receivedDateTime:"2027-01-01T00:00:00Z"})],scannedMessages:1},
    {messages:[msg("a","Acme Fund report","known@example.test")],scannedMessages:0},
    {messages:[msg("a","Acme Fund report","known@example.test")],scannedMessages:1,continuationCursor:"repeat"}
  ]){
    const service=f.make(async()=>page);
    await assert.rejects(service.scan({user,since:start,continuationCursor:"repeat"}),{statusCode:502});
    assert.equal(fs.existsSync(f.file),false);
  }
});
test("corrupt existing evidence is never silently overwritten or read as empty",async t=>{
  const f=fixture(t), corrupt='{"version":1,"entries":"invalid"}';
  fs.writeFileSync(f.file,corrupt);
  const service=f.make(async()=>({messages:[msg("a","Acme Fund report","known@example.test")],scannedMessages:1}));
  await assert.rejects(service.scan({user,since:start}),{statusCode:502});
  assert.throws(()=>service.snapshot(user),{statusCode:502});
  assert.equal(fs.readFileSync(f.file,"utf8"),corrupt);
});
test("retention expires review metadata and contact observations without mutating originals or read-only view",async t=>{
  const f=fixture(t);
  const service=f.make(async()=>({messages:[msg("a","Acme Fund report","known@example.test")],scannedMessages:1}));
  await service.scan({user,since:start});const saved=fs.readFileSync(f.file,"utf8");
  const original=JSON.stringify(f.rows);
  f.advance((RETENTION_DAYS+1)*86400000);
  const feed=service.snapshot(user);
  assert.equal(feed.retainedCount,0);assert.equal(feed.observedSavedContacts,0);
  assert.equal(fs.readFileSync(f.file,"utf8"),saved); // GET view never writes
  const next=f.make(async()=>({messages:[],scannedMessages:0}));
  await next.scan({user,since:start});
  assert.equal(JSON.parse(fs.readFileSync(f.file,"utf8")).entries.length,0);
  assert.equal(JSON.stringify(f.rows),original);
});
test("capacity is bounded and disclosed; only newest retained candidates are returned",async t=>{
  const f=fixture(t), store=f.build(),index=buildWatchIndex(f.rows);
  for(let offset=0;offset<MAX_ROWS+1;offset+=25){
    const messages=Array.from({length:Math.min(25,MAX_ROWS+1-offset)},(_,i)=>{
      const n=offset+i;
      return msg("m"+n,"Acme Fund report "+n,"known@example.test",{receivedDateTime:new Date(Date.parse(stamp)+n*1000).toISOString()});
    });
    store.recordPage({messages,index});
  }
  const feed=store.snapshot({index});
  assert.equal(feed.retainedCount,MAX_ROWS);assert.equal(feed.capacityLimited,true);
  assert.equal(feed.rows[0].subject,"Acme Fund report "+MAX_ROWS);
  assert.ok(!feed.rows.some(row=>row.subject==="Acme Fund report 0"));
  assert.equal(JSON.parse(fs.readFileSync(f.file,"utf8")).entries.length,MAX_ROWS);
});
test("atomic write failure preserves prior evidence and allows retry",async t=>{
  const f=fixture(t),index=buildWatchIndex(f.rows),a=msg("a","Acme Fund report","known@example.test"),b=msg("b","River Ventures report","new@example.test");
  f.build().recordPage({messages:[a],index});
  const initial=fs.readFileSync(f.file,"utf8");
  const broken=createPortfolioCorrespondenceEvidenceStore({file:f.file,now:f.now,fsImpl:{...fs,renameSync(){throw Error("synthetic interruption");}}});
  assert.throws(()=>broken.recordPage({messages:[b],index}),{statusCode:502});
  assert.equal(fs.readFileSync(f.file,"utf8"),initial);
  assert.equal(f.build().recordPage({messages:[b],index}).newReviewRows,1);
});
test("existing durable poller runs bounded review pages, resumes catch-up and never stages proposals",async t=>{
  const f=fixture(t);const calls=[];
  const service=f.make(async options=>{
    calls.push(options);
    const messages=[msg("a","Acme Fund report","known@example.test")];
    return {messages,scannedMessages:1,continuationCursor:calls.length<3?"next-"+calls.length:""};
  });
  const readJsonFile=(file,fallback)=>{try{return JSON.parse(fs.readFileSync(file,"utf8"));}catch(error){if(error.code==="ENOENT")return fallback;throw error;}};
  const poller=createAiEmailPollingService({stateFile:path.join(f.dir,"state.json"),lockFile:path.join(f.dir,"lease"),enabled:true,
    checkForNewEmails:service.scan,readJsonFile,writeJsonFile:()=>{throw Error("not used");},now:f.now,
    initialLookbackMinutes:7*24*60,overlapMinutes:5,maxPagesPerRun:2,maxRetries:0});
  const first=await poller.runScheduled({user});
  assert.equal(first.status,"catching-up");assert.equal(first.counts.processed,1);assert.equal(first.counts.proposalsCreated,0);
  const second=await poller.runScheduled({user});
  assert.equal(second.status,"completed");assert.equal(second.counts.processed,0);assert.equal(second.counts.proposalsCreated,0);
  assert.equal(second.checkpointAt,f.now().toISOString());assert.equal(service.snapshot(user).retainedCount,1);
  assert.equal(calls[2].continuationCursor,"next-2");
});
test("disabled independent monitor performs no mailbox or evidence work",async()=>{
 let polled=0;
 const m=createInternalEmailMonitor({config:()=>({enabled:false,autoEnabled:false,intakeEnabled:true,
  graphConfigured:true,allowedSendersConfigured:true,user}),coordinator:createIntakeCoordinator(),poll:async()=>{polled++;}});
 assert.equal(await m.tick(),"disabled");assert.equal(polled,0);
});
test("monitor wiring is opt-in, independent, reviewer-only and read-only for UI/daily brief",()=>{
 const server=fs.readFileSync(path.join(__dirname,"../server.js"),"utf8"), app=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8");
 assert.match(server,/BV_PORTFOLIO_CORRESPONDENCE_MONITOR_ENABLED==="true"/);
 assert.match(server,/bv-portfolio-correspondence-state\.json/);assert.match(server,/bv-portfolio-correspondence\.lock/);
 assert.match(server,/checkForNewEmails:portfolioCorrespondence\.scan/);
 const start=server.indexOf('url.pathname==="/api/bv-intelligence/portfolio-correspondence-monitor"');
 const end=server.indexOf('url.pathname==="/api/bv-intelligence/portfolio-correspondence-preview"',start);
 const route=server.slice(start,end);
 assert.ok(start>=0&&end>start);assert.match(route,/authorizedReviewer\(user\)/);assert.match(route,/TEAM_USERS\[user.email\]/);assert.match(route,/private, no-store/);
 assert.match(route,/portfolioCorrespondenceView\(user\)/);assert.doesNotMatch(route,/runScheduled|\.tick\(|saveAiUpdateProposal|writeJsonFile|sendEmail/);
 const scheduled=server.slice(server.indexOf("const monitor = internalEmailMonitor.status();",server.indexOf("if (require.main === module)")));
 assert.ok(scheduled.indexOf("await internalEmailMonitor.tick()")<scheduled.indexOf("await discoveryMonitor.tick()"));
 assert.ok(scheduled.indexOf("await discoveryMonitor.tick()")<scheduled.indexOf("await portfolioCorrespondenceMonitor.tick()"));
 const ui=app.slice(app.indexOf("function mountBvPortfolioCorrespondenceMonitor"),app.indexOf("function mountBvPortfolioCorrespondencePreview"));
 assert.match(ui,/currentUser\?\.email\?\.toLowerCase/);assert.match(ui,/\.textContent=value/);
 assert.match(ui,/scope===bvTaskScopeKey\(\)/);assert.match(ui,/capacity was reached/);
 assert.doesNotMatch(ui,/innerHTML|approve-ai|stage-historical|match-new-deal/);
});
