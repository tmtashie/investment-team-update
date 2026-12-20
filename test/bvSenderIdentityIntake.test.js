const test = require("node:test");
const assert = require("node:assert/strict");
const { createAiEmailIntakeService } = require("../services/aiEmailIntakeService");

const user = { role: "master-editor", email: "reviewer@example.test" };
const now = new Date("2026-12-18T12:00:00Z");
const hold = /potential sender-impersonation warning/i;
function fixture({ legacy = false, scoped = false, prior = null, proposals = [], warning = "Potential Impersonation", withPdf = true, pdfExtract = null } = {}) {
  const message = {
    id: "message-1", internetMessageId: "<message-1@example.test>", sender: "reports@example.test",
    subject: "Example Company operating update", receivedDateTime: "2026-12-17T12:00:00Z",
    bodyContentType: "text", body: "Example Company revenue increased this quarter. The operating report shows new customers, revenue, and ongoing financial results. " + warning
  };
  if (withPdf) {
    message.hasAttachments = true;
    message.pdfAttachments = [{ id: "pdf-1", name: "report.pdf", contentBytes: "YQ==" }];
  }
  const counts = { ai: 0, pdf: 0, uploads: 0, proposals: 0, reconciliations: 0, checkpoints: 0 };
  let saved = prior;
  const service = createAiEmailIntakeService({
    graphMailService: {
      isConfigured: () => true,
      fetchIntakeMessages: async ({ selectMessage }) => ({
        messages: selectMessage(message) ? [message] : [], folder: { displayName: "Inbox" }, scannedMessages: 1
      }),
      fetchIntakeMessageById: async (id, { selectMessage }) => {
        assert.equal(id, message.id);
        assert.equal(selectMessage(message), true);
        return message;
      }
    },
    stateService: {
      findByMessage: () => saved,
      messageDedupeKey: m => m.internetMessageId,
      upsertEntry: entry => { counts.checkpoints++; saved = entry; }
    },
    allowedSenders: message.sender,
    ...(scoped ? { senderInvestmentScopes: JSON.stringify({ [message.sender]: ["holding-1"] }) } : {}),
    hasAnySourceProposal: () => proposals.length > 0,
    sourceProposalSnapshot: () => proposals,
    readInvestments: () => [{ id: "holding-1", company: "Example Company", entity: "Example Investor" }],
    filterInvestmentsForUser: rows => rows,
    readReportProposals: () => proposals,
    ...(legacy ? {} : { analyzePotentialNewDeals: async () => { counts.ai++; throw Error("Analyzer sentinel"); } }),
    analyzeInvestmentUpdate: async () => { counts.ai++; throw Error("Analyzer sentinel"); },
    extractPdfTextFromUpload: async () => { counts.pdf++; if(pdfExtract)return pdfExtract; throw Error("PDF sentinel"); },
    saveUpload: () => { counts.uploads++; throw Error("Unexpected upload"); },
    saveAiUpdateProposal: () => { counts.proposals++; throw Error("Unexpected write"); },
    reconcilePendingSourceOpportunities: () => { counts.reconciliations++; throw Error("Unexpected reconciliation"); }
  });
  return { service, message, counts, entry: () => saved, candidate: {
    graphMessageId: message.id, internetMessageId: message.internetMessageId, sender: message.sender,
    receivedDateTime: message.receivedDateTime, eligibilityStatus: prior ? "previously-skipped" : "not-yet-ingested"
  } };
}
function assertNoAnalysis(f, checkpoints = 0) {
  assert.deepEqual(f.counts, { ai: 0, pdf: 0, uploads: 0, proposals: 0, reconciliations: 0, checkpoints });
}

test("scheduled/manual intake holds an approved sender's warning before both body and PDF analysis, including legacy and scoped paths", async () => {
  for (const options of [{}, { legacy: true }, { scoped: true }]) {
    for (const scheduled of [false, true]) {
      const f = fixture(options);
      const result = await f.service.checkForNewEmails({ user, ...(scheduled ? { since: "2026-12-17T00:00:00Z" } : {}) });
      assert.equal(result.skipped, 1);
      assert.equal(result.failed, 0);
      assert.equal(result.proposalsCreated, 0);
      assert.match(result.results[0].reason, hold);
      assert.equal(f.entry().status, "skipped");
      assert.match(f.entry().dispositionReason, hold);
      assert.deepEqual(f.entry().proposalIds, []);
      assert.deepEqual(f.entry().attachmentHashes, []);
      assertNoAnalysis(f, 1);
      const duplicate = await f.service.checkForNewEmails({ user });
      assert.equal(duplicate.skipped, 1);
      assertNoAnalysis(f, 1);
    }
  }
});

test("HTML, quoted-history and preview-only warnings are retained before normalization", async () => {
  for (const kind of ["html", "quoted", "preview"]) {
    const f = fixture({ warning: "" });
    if (kind === "html") {
      f.message.bodyContentType = "html";
      f.message.body += "<div>Potential <strong>Impersonation</strong></div>";
    } else if (kind === "quoted") {
      f.message.body += "\n-----Original Message-----\nSomeone may be impersonating the sender.";
    } else {
      f.message.bodyPreview = "The sender’s identity could not be verified.";
    }
    const result = await f.service.checkForNewEmails({ user });
    assert.equal(result.skipped, 1);
    assert.match(result.results[0].reason, hold);
    assertNoAnalysis(f, 1);
  }
});

test("reanalysis with an existing pending proposal refuses before reconciliation and leaves prior proposal unchanged", async () => {
  const proposal = { id: "pending-1", status: "pending", opportunityId: "example", version: "original" };
  const proposals = [proposal];
  const f = fixture({ proposals });
  await assert.rejects(f.service.reanalyzeMessage({ user, graphMessageId: f.message.id, expectedInternetMessageId: f.message.internetMessageId }),
    error => error.statusCode === 409 && hold.test(error.message));
  assert.deepEqual(proposals, [{ id: "pending-1", status: "pending", opportunityId: "example", version: "original" }]);
  assertNoAnalysis(f);
});

test("preserved skipped source and exact historical recovery cannot bypass the warning hold", async () => {
  const prior = { graphMessageId: "message-1", internetMessageId: "<message-1@example.test>", sender: "reports@example.test",
    status: "skipped", proposalIds: [], processedAt: "2026-12-17T12:01:00Z" };
  const f = fixture({ prior });
  await assert.rejects(f.service.reanalyzeMessage({ user, graphMessageId: f.message.id, recoverSkipped: true }),
    error => error.statusCode === 409 && hold.test(error.message));
  await assert.rejects(f.service.recoverHistoricalSource({ user, candidate: f.candidate, now }),
    error => error.statusCode === 409 && hold.test(error.message));
  assert.equal(f.entry(), prior);
  assertNoAnalysis(f);
  const fresh = fixture();
  await assert.rejects(fresh.service.recoverHistoricalSource({ user, candidate: fresh.candidate, now }),
    error => error.statusCode === 409 && hold.test(error.message));
  assertNoAnalysis(fresh);
});

test("benign external-email notices still reach ordinary analysis", async () => {
  for (const legacy of [false, true]) {
    const f = fixture({ legacy, warning: "External email: Be cautious with links and attachments.", withPdf: false });
    const result = await f.service.checkForNewEmails({ user });
    assert.equal(result.failed, 1);
    assert.match(result.results[0].reason, /Analyzer sentinel/);
    assert.equal(f.counts.ai, 1);
    assert.equal(f.counts.proposals, 0);
  }
});

const workbookHold=/Spreadsheet attachment requires owner-specific review/i;
test("mixed investor workbook packages are held before automatic body, PDF, AI and proposal actions", async () => {
  for (const options of [{}, { legacy:true }, { scoped:true }]) {
    for (const [key,attachment] of [
      ["attachments",{id:"w1",name:"Class A Accounts.xlsx",contentBytes:"YQ=="}],
      ["unresolvedAttachments",{id:"w2",name:"Capital.xlsm"}],
      ["skippedAttachments",{id:"w3",name:"Accounts.XLSB"}],
      ["attachments",{id:"w4",name:"report.bin",contentType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}],
      ["skippedAttachments",{id:"w5",name:"financial.csv"}]
    ]) {
      const f=fixture({...options,warning:""});
      f.message[key]=[attachment];
      const result=await f.service.checkForNewEmails({user});
      assert.equal(result.skipped,1);
      assert.equal(result.proposalsCreated,0);
      assert.match(result.results[0].reason,workbookHold);
      assert.deepEqual(f.entry().proposalIds,[]);
      assertNoAnalysis(f,1);
    }
  }
});

test("spreadsheet inspection is metadata-only and blocks historical preview staging or replay",async()=>{
  const f=fixture({warning:""});
  f.message.attachments=[{id:"x",name:"Class A accounts.xlsx",contentBytes:"YQ=="}];
  f.message.skippedAttachments=[{id:"y",name:"Class B accounts.xls"}];
  const inspected=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
  assert.equal(inspected.recoveryPreview.status,"blocked");
  assert.equal(inspected.attention.kind,"inspection-hold");
  assert.equal(inspected.investmentIdentity.status,"unresolved");
  assert.match(inspected.recoveryPreview.reason,workbookHold);
  assert.deepEqual(inspected.attachments.filter(a=>a.status.includes("Spreadsheet")).map(a=>a.name),["Class A accounts.xlsx","Class B accounts.xls"]);
  assert.ok(inspected.attachments.every(a=>!a.text&&!a.evidence&&!a.continuation));
  assertNoAnalysis(f);
  await assert.rejects(f.service.stageHistoricalReportPreview({user,candidate:f.candidate,confirm:true,previewFingerprint:"a".repeat(64),now}),e=>e.statusCode===409&&workbookHold.test(e.message));
  await assert.rejects(f.service.recoverHistoricalSource({user,candidate:f.candidate,now}),e=>e.statusCode===409&&workbookHold.test(e.message));
  await assert.rejects(f.service.inspectHistoricalSource({user:{role:"editor"},candidate:f.candidate,now}),e=>e.statusCode===403);
  assertNoAnalysis(f);
});

test("spreadsheet reanalysis preserves existing pending proposals, including MIME-only detection",async()=>{
  const proposals=[{id:"p",status:"pending",version:"unchanged"}];
  const f=fixture({warning:"",proposals});
  f.message.unresolvedAttachments=[{id:"w",name:"unknown.dat",contentType:"application/vnd.ms-excel"}];
  await assert.rejects(f.service.reanalyzeMessage({user,graphMessageId:f.message.id}),e=>e.statusCode===409&&workbookHold.test(e.message));
  assert.deepEqual(proposals,[{id:"p",status:"pending",version:"unchanged"}]);
  assertNoAnalysis(f);
});

test("monthly report and investor meeting titles provide discoverability, loan sources require review",async()=>{
  const {historicalAttentionForSubject}=require("../services/aiEmailIntakeService");
  assert.equal(historicalAttentionForSubject("Example Reporting August 2026").kind,"portfolio-report");
  assert.equal(historicalAttentionForSubject("2026 Investor Meeting - Zoom and deck").kind,"portfolio-report");
  assert.equal(historicalAttentionForSubject("Loan to Example Borrower").kind,"inspection-hold");
  assert.equal(historicalAttentionForSubject("Distribution Notice – Example Fund").kind,"fund-notice");
  assert.equal(historicalAttentionForSubject("Monthly sale on wine"),null);
  for(const legacy of [false,true]){
    const f=fixture({legacy,warning:"",withPdf:false});
    f.message.subject="Loan to Example Borrower";
    const result=await f.service.checkForNewEmails({user});
    assert.equal(result.skipped,1);
    assertNoAnalysis(f,1);
  }
});

test("signature requests, subscription invitations and explicitly dated tax-form subjects are review-only",async()=>{
  const {historicalAttentionForSubject}=require("../services/aiEmailIntakeService");
  for(const subject of ["Line of Credit - Signature","Re: Example K1 2025","Subscription invitation for Example LLC","2025 Schedule K-1","Signing of credit agreement"]){
    assert.equal(historicalAttentionForSubject(subject).kind,"inspection-hold");
    for(const legacy of [false,true]){
      const f=fixture({legacy,warning:"",withPdf:false});f.message.subject=subject;
      const result=await f.service.checkForNewEmails({user});
      assert.equal(result.skipped,1);assert.equal(result.proposalsCreated,0);assertNoAnalysis(f,1);
    }
  }
  assert.equal(historicalAttentionForSubject("Line of Credit operating update"),null);
});

const transactionHold=/Transaction-document attachment requires separate original-source review/;
test("historical transaction-document filename holds the entire source before parse or analysis",async()=>{
  for(const [key,name] of [
    ["pdfAttachments","Example_SAFE_Investor.pdf"],
    ["attachments","Subscription Agreement - Member.pdf"],
    ["unresolvedAttachments","Convertible Promissory Note.docx"],
    ["attachments","1_Promissory_Note.docx"],
    ["unresolvedAttachments","2_Warrant_Agreement.docx"],
    ["skippedAttachments","3_Note_Purchase_Agreement.docx"],
    ["attachments","Loan Agreement.pdf"],
    ["attachments","Credit Agreement.pdf"],
    ["skippedAttachments","Distribution Notice.pdf"],
    ["attachments","Simple Agreement for Future Equity.pdf"]
  ]){
    const f=fixture({warning:""});
    f.message.subject="Re: Example Company Update";
    f.message[key]=[{id:"transaction",name,contentBytes:"YQ=="}];
    const result=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
    assert.equal(result.attention.kind,"inspection-hold");
    assert.equal(result.historicalAnalysisAllowed,false);
    assert.equal(result.recoveryPreview.status,"blocked");
    assert.match(result.recoveryPreview.reason,transactionHold);
    assert.ok(result.attachments.some(a=>a.name===name&&a.status.includes("Transaction document")));
    assert.ok(result.attachments.every(a=>!a.text&&!a.evidence&&!a.continuation));
    await assert.rejects(f.service.recoverHistoricalSource({user,candidate:f.candidate,now}),e=>e.statusCode===409&&transactionHold.test(e.message));
    await assert.rejects(f.service.stageHistoricalReportPreview({user,candidate:f.candidate,confirm:true,previewFingerprint:"a".repeat(64),now}),e=>e.statusCode===409&&transactionHold.test(e.message));
    await assert.rejects(f.service.inspectHistoricalSource({user,candidate:f.candidate,attachmentSelection:{index:0,fingerprint:"a".repeat(64),offset:0},now}),e=>e.statusCode===409&&transactionHold.test(e.message));
    assertNoAnalysis(f);
  }
});
test("transaction-document reanalysis refuses without altering a pending proposal",async()=>{
  const proposals=[{id:"p",status:"pending",version:"unchanged"}];
  const f=fixture({warning:"",proposals});
  f.message.pdfAttachments=[{id:"p",name:"Example_SAFE_Investor.pdf",contentBytes:"YQ=="}];
  await assert.rejects(f.service.reanalyzeMessage({user,graphMessageId:f.message.id}),e=>e.statusCode===409&&transactionHold.test(e.message));
  assert.deepEqual(proposals,[{id:"p",status:"pending",version:"unchanged"}]);
  assertNoAnalysis(f);
});
test("ordinary attachment names remain inspectable; ordinary safe wording is not a legal document filename",async()=>{
  const f=fixture({warning:""});
  f.message.pdfAttachments=[{id:"p",name:"Operating safe practices report.pdf",contentBytes:"YQ=="}];
  const result=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
  assert.equal(result.historicalAnalysisAllowed,true);
  assert.notEqual(result.attention?.kind,"inspection-hold");
  assert.equal(f.counts.pdf,1);
  assert.equal(f.counts.ai,0);
});
test("generic historical analysis requires successful exact source inspection in client",()=>{
  const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
  assert.match(app,/button\.dataset\.inspectionRequired==="true"&&button\.dataset\.inspectionAllowed!=="true"/);
  assert.match(app,/button\.textContent="Analyze this source for review";\s*button\.dataset\.inspectionRequired="true";\s*button\.disabled=true/);
  assert.match(app,/analysisButton\.dataset\.inspectionAllowed=result\.historicalAnalysisAllowed===true\?"true":"false"/);
});

test("document availability notices remain source review only across historical and automatic paths",async()=>{
  const {historicalAttentionForSubject}=require("../services/aiEmailIntakeService");
  for(const subject of ["Fw: Your Example Account Statement is Now Available","Example financial statements are available","Example Q3 investor report has been available","Capital Account Statements are now available","New tax documents available","Updated offering documents available"]){
    assert.equal(historicalAttentionForSubject(subject)?.kind,"portal-notice",subject);
    for(const options of [{},{legacy:true},{scoped:true}]){
      const f=fixture({...options,warning:"",withPdf:false});
      f.message.subject=subject;
      const result=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
      assert.equal(result.attention.kind,"portal-notice");
      assert.equal(result.historicalAnalysisAllowed,false);
      await assert.rejects(f.service.recoverHistoricalSource({user,candidate:f.candidate,now}),e=>e.statusCode===409&&/Document availability notice/.test(e.message));
      assertNoAnalysis(f);
      const intake=await f.service.checkForNewEmails({user});
      assert.equal(intake.skipped,1);
      assert.equal(intake.proposalsCreated,0);
      assertNoAnalysis(f,1);
    }
  }
  for(const subject of ["Quarterly report Q3 2026","Account statement shows new balance","Financial statements are not available","Investor report discusses financial results"]){
    assert.notEqual(historicalAttentionForSubject(subject)?.kind,"portal-notice",subject);
  }
});

const valuationHold=/Valuation or appraisal document requires separate original-source review/;
test("valuation correspondence is reviewed as original document evidence, never generic analysis",async()=>{
  const {historicalAttentionForSubject}=require("../services/aiEmailIntakeService");
  for(const subject of ["Example Property Valuation","Example LP valuation summary","Example appraisal report","Example valuation as of 2026"]){
    assert.equal(historicalAttentionForSubject(subject)?.kind,"inspection-hold",subject);
  }
  assert.equal(historicalAttentionForSubject("Example Quarterly Report Q3 2026").kind,"portfolio-report");
  assert.notEqual(historicalAttentionForSubject("Operating update discusses valuation and sales")?.kind,"inspection-hold");
  const combinedText="Investment summary file\nInvestor(s): Lee A. Beaman\nExample Property LP\nValuation as of November 2026";
  const pdfExtract={combinedText,pages:[{pageNumber:1,text:combinedText}],pageCount:1};
  for(const byTitle of [true,false]){
    for(const options of [{},{legacy:true},{scoped:true}]){
      const f=fixture({...options,warning:"",pdfExtract});
      f.message.subject=byTitle?"Example Property Valuation":"Example Company Update";
      f.message.pdfAttachments[0].name=byTitle?"statement.pdf":"Example_Valuation_11_2026.pdf";
      const inspected=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
      assert.equal(inspected.attention.kind,"inspection-hold");
      assert.equal(inspected.historicalAnalysisAllowed,false);
      assert.equal(inspected.recoveryPreview.status,"blocked");
      assert.match(inspected.recoveryPreview.reason,valuationHold);
      assert.equal(inspected.attachments[0].status,"Extracted");
      assert.deepEqual(inspected.attachments[0].evidence.scope,{types:["Investment summary or valuation"],owners:["Lee Beaman"],pages:[1]});
      await assert.rejects(f.service.recoverHistoricalSource({user,candidate:f.candidate,now}),e=>e.statusCode===409&&valuationHold.test(e.message));
      await assert.rejects(f.service.stageHistoricalReportPreview({user,candidate:f.candidate,confirm:true,previewFingerprint:"a".repeat(64),now}),e=>e.statusCode===409&&valuationHold.test(e.message));
      assert.deepEqual(f.counts,{ai:0,pdf:1,uploads:0,proposals:0,reconciliations:0,checkpoints:0});
      const intake=await f.service.checkForNewEmails({user});
      assert.equal(intake.skipped,1);assert.equal(intake.proposalsCreated,0);assert.match(f.entry().dispositionReason,valuationHold);
      assert.deepEqual(f.counts,{ai:0,pdf:1,uploads:0,proposals:0,reconciliations:0,checkpoints:1});
    }
  }
});
test("valuation attachments in any provider metadata bucket hold reanalysis, preserving pending proposals",async()=>{
  for(const key of ["attachments","unresolvedAttachments","skippedAttachments","pdfAttachments"]){
    const proposals=[{id:"p",status:"pending",version:"unchanged"}];
    const f=fixture({warning:"",proposals});
    f.message[key]=[{id:"p",name:"Example_Valuation_11_2026.pdf",contentBytes:"YQ=="}];
    await assert.rejects(f.service.reanalyzeMessage({user,graphMessageId:f.message.id}),e=>e.statusCode===409&&valuationHold.test(e.message));
    assert.deepEqual(proposals,[{id:"p",status:"pending",version:"unchanged"}]);
    assertNoAnalysis(f);
  }
});
test("document heading cues preserve plural owner labels without asserting unique ownership",()=>{
  const {statementScope}=require("../services/statementReview");
  assert.deepEqual(statementScope({pages:[{pageNumber:1,text:"Investment summary file\nINVESTOR(S): Lee A. Beaman"},{pageNumber:2,text:"Investor name: Beaman Ventures LP"}]}),
    {types:["Investment summary or valuation"],owners:["Lee Beaman","Beaman Ventures"],pages:[1,2]});
  assert.deepEqual(statementScope({pages:[{pageNumber:1,text:"Mention of Lee A. Beaman and Beaman Ventures in correspondence"}]}),{types:[],owners:[],pages:[]});
});

test("exact historical inspection returns a stable viewer-and-source scoped display key, not an access token",async()=>{
  const f=fixture({warning:"",withPdf:false});
  f.message.subject="Example Account Statement is Now Available";
  const first=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
  const repeat=await f.service.inspectHistoricalSource({user,candidate:{...f.candidate},now});
  assert.match(first.sourceReviewKey,/^[a-f0-9]{64}$/);
  assert.equal(first.sourceReviewKey,repeat.sourceReviewKey);
  const other=await f.service.inspectHistoricalSource({user:{...user,email:"another@example.test"},candidate:f.candidate,now});
  assert.notEqual(other.sourceReviewKey,first.sourceReviewKey);
  // Exact duplicate subject/date but different original source.
  f.message.id="message-2";f.message.internetMessageId="<message-2@example.test>";
  const distinct=await f.service.inspectHistoricalSource({user,candidate:{...f.candidate,graphMessageId:f.message.id,internetMessageId:f.message.internetMessageId},now});
  assert.notEqual(distinct.sourceReviewKey,first.sourceReviewKey);
  await assert.rejects(f.service.inspectHistoricalSource({user,candidate:{...f.candidate,graphMessageId:first.sourceReviewKey},now}));
  assertNoAnalysis(f);
});
