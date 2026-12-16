const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const app = fs.readFileSync(path.join(__dirname, "../public/app.js"), "utf8");
const extract = (start, end) => {
  const a = app.indexOf(start), b = app.indexOf(end, a + start.length);
  assert.ok(a >= 0 && b > a, "UI function boundaries exist");
  return app.slice(a, b);
};
const reviewContext = (master = true) => {
  const context = vm.createContext({
    isMasterEditor: () => master,
    getAiWarningMessage: item => String(item),
    formatDiagnosticDateTime: value => value,
    renderUnverifiedClaims: items => "unverified only: " + items.length
  });
  vm.runInContext(extract("function escapeHtml(", "function normalizeMoneyString("), context);
  vm.runInContext(extract("function isExplicitForwardedReport(", "function renderAiUpdateProposalDetail("), context);
  return context;
};
const proposal = data => ({
  proposalType: "investment-update", investmentId: "holding",
  opportunityId: "forwarded-report-" + "a".repeat(24), status: "pending", extractedData: data
});
test("saved forwarded review is restricted to explicitly matched reports and Master Editor", () => {
  const report = proposal({source: {originalText: "private report"}});
  assert.equal(reviewContext(false).renderForwardedReportSourceReview(report), "");
  const context = reviewContext();
  assert.equal(context.renderForwardedReportSourceReview({...report, proposalType: "new-deal"}), "");
  assert.equal(context.renderForwardedReportSourceReview({...report, investmentId: ""}), "");
  assert.equal(context.renderForwardedReportSourceReview({...report, opportunityId: "other"}), "");
  assert.match(context.renderForwardedReportSourceReview(report), /private report/);
});
test("saved report uses escaped bounded evidence, timestamps and separated cautions", () => {
  const result = reviewContext().renderForwardedReportSourceReview(proposal({
    analyzedAt: "2026-12-16T06:41:00Z",
    source: {originalText: "<script>alert('x')</script>" + "a".repeat(16000) + "SECRET_END"},
    warnings: ["<img src=x>", "same"], unresolved: ["same"],
    unverifiedClaims: [{field: "unsupported"}, null]
  }));
  assert.match(result, /&lt;script&gt;/);
  assert.doesNotMatch(result, /<script>|<img|SECRET_END/);
  assert.match(result, /16,000 characters/);
  assert.match(result, /Last analyzed: 2026-12-16/);
  assert.match(result, /not independently authenticated/);
  assert.match(result, /Analysis cautions \(2\)/);
  assert.match(result, /Unverified claims — not staged as facts \(1\)/);
  assert.match(result, /unverified only: 1/);
  assert.match(result, /No mailbox access/);
  assert.match(reviewContext().renderForwardedReportSourceReview(proposal({})), /No saved report excerpt/);
});
test("funding historical candidates expose inspection only, ordinary report can be selected", () => {
  function element(tag) {
    return {tag, children: [], dataset: {}, append(child) { this.children.push(child); },
      replaceChildren() { this.children = []; }, addEventListener() {}};
  }
  const out = element("output"), context = vm.createContext({
    bvHistoricalPreviewOutput: out, document: {createElement: element},
    formatDiagnosticDateTime: x => x,
    addHistoricalInspectionButton: (row, token) => row.append({tag: "inspection", token})
  });
  vm.runInContext(extract("function renderBvHistoricalPreview(", "function addHistoricalInspectionButton("), context);
  const message = {subject:"Capital call", sender:"approved@example.test", receivedDateTime:"2026-12-16",
    eligibilityStatus:"previously-skipped", eligibilityReason:"Preserved", recoveryToken:"a".repeat(64)};
  context.renderBvHistoricalPreview({messages:[
    {...message, attention:{kind:"funding-action", label:"Possible funding action"}},
    {...message, subject:"New capital call",eligibilityStatus:"not-yet-ingested",attention:{kind:"funding-action",label:"Possible funding action"}},
    {...message, subject:"Updated documents available",attention:{kind:"portal-notice",label:"Document availability"}},
    {...message, subject:"Newsletter",eligibilityStatus:"not-yet-ingested",attention:{kind:"portfolio-report", label:"Portfolio report"}},
    {...message, subject:"Report retry",eligibilityStatus:"retry-eligible",attention:{kind:"portfolio-report",label:"Portfolio report"}}
  ], window:{fromDate:"2026-12-01", throughDate:"2026-12-16"}});
  const cards = out.children.filter(child => child.tag === "article");
  assert.equal(cards.length, 5);
  for(const card of cards.slice(0,3)){
    assert.ok(card.children.some(child => child.tag === "inspection"));
    assert.ok(card.children.some(child => /source inspection only/.test(child.textContent)));
    assert.ok(!card.children.some(child => child.tag === "button"));
  }
  for(const card of cards.slice(3)){
    assert.ok(card.children.some(child => child.tag === "inspection"));
    assert.ok(card.children.some(child => child.tag === "button" && /Analyze this source/.test(child.textContent)));
  }
});
test("detail renders source panel and uses explicit single-pending refresh confirmation", () => {
  const detail = extract("function renderAiUpdateProposalDetail(", "function renderResearchLibrary(");
  assert.match(detail, /renderForwardedReportSourceReview\(proposal\)/);
  assert.match(detail, /Refresh this pending report/);
  const action = extract('if (action === "reanalyze-source-message" && proposalId)', 'if (action === "reject-ai-proposal"');
  assert.match(action, /!isMasterEditor\(\).*pending.status !== "pending"/);
  assert.match(action, /Refresh only this pending forwarded investment report/);
});

test("historical inspection remains read-only and returns source text without a task action",()=>{
  const inspection=extract("async function inspectSkippedSourceClick(", "async function monitorManualIntake(");
  assert.match(inspection,/output\.textContent = lines\.filter/);
  assert.match(inspection,/if \(historical\) \{/);
  assert.match(inspection,/attachmentSelection:selected/);
  assert.match(inspection,/SAVED INVESTMENT IDENTITY — READ ONLY/);
  assert.match(inspection,/Historical update recovery preview \(read only\)/);
  assert.match(inspection,/quote\.textContent=item\.text/);
  assert.match(inspection,/No safe unique candidate established/);
  assert.match(inspection,/excerpt\.textContent=/);
  assert.match(inspection,/if \(\["funding-action","portal-notice"\]\.includes\(result\.attention\?\.kind\)\) return;/);
  assert.match(inspection,/this was inspection only/);
  const server=fs.readFileSync(path.join(__dirname,"../server.js"),"utf8");
  const start=server.indexOf('url.pathname==="/api/bv-intelligence/historical-inspect"');
  assert.ok(start>0);
  const route=server.slice(start,server.indexOf('url.pathname === "/api/ai-email-intake/preview"',start));
  assert.match(route,/TEAM_USERS\[user.email\]\?\.role!=="master-editor"/);
  assert.match(route,/selection\.resolve\(user,payload\.inspectionToken\)/);
  assert.match(route,/intakeCoordinator\.run\(\(\)=>aiEmailIntakeService\.inspectHistoricalSource\(\{user,candidate,attachmentSelection:payload\.attachmentSelection===undefined\?null:payload\.attachmentSelection\}\)\)/);
  assert.doesNotMatch(route,/recoverHistoricalSource|reanalyzeMessage|saveAiUpdateProposal/);
});
