const test = require("node:test");
const assert = require("node:assert/strict");
const {
  applyApprovedAiUpdateProposalToInvestment,
  buildApprovedMaterialDevelopmentsReportUpdate
} = require("../services/aiUpdateProposalApplyService");

function createProposal() {
  return {
    id: "proposal-123",
    investmentId: "healing-id",
    sourceType: "PDF",
    sourceIdentifier: "PDF | Healing Board Deck.pdf",
    sourceDate: "2026-08-28",
    reviewedBy: "approver@example.test",
    reviewedAt: "2026-08-28T20:30:00.000Z",
    summary: "• 5 Units Sold (3 RaaS + 2 DP).",
    documents: [
      {
        name: "Healing Board Deck.pdf",
        url: "/uploads/healing-board-deck.pdf",
        storedName: "healing-board-deck.pdf"
      }
    ],
    extractedData: {
      source: {
        filename: "Healing Board Deck.pdf"
      },
      materialDevelopments: [
        {
          category: "sales performance",
          summary: "5 Units Sold (3 RaaS + 2 DP).",
          sourceEvidence: "5 Units Sold (3 RaaS + 2 DP)",
          sourcePage: 3,
          evidenceStatus: "verified",
          confidence: 95,
          riskLevel: "low",
          importance: "medium",
          verification: {
            numericMatchFound: true,
            contextMatchFound: true
          }
        },
        {
          category: "financial",
          summary: "Revenue increased to 21.7M.",
          sourceEvidence: "",
          sourcePage: 9,
          evidenceStatus: "unresolved",
          confidence: 97
        }
      ],
      unverifiedClaims: [
        {
          field: "revenue",
          value: "21.7M",
          evidenceStatus: "unresolved"
        }
      ]
    },
    proposedChanges: [
      {
        field: "revenue",
        proposedValue: "21.7M",
        evidenceStatus: "unresolved"
      }
    ]
  };
}

test("approved verified material developments build a report update with source and evidence audit metadata", () => {
  const update = buildApprovedMaterialDevelopmentsReportUpdate(
    createProposal(),
    "approver@example.test",
    "2026-08-28T20:30:00.000Z"
  );

  assert.equal(update.type, "AI Material Developments");
  assert.equal(update.date, "2026-08-28");
  assert.equal(update.sourceType, "PDF");
  assert.equal(update.aiProposalId, "proposal-123");
  assert.equal(update.aiApprovedBy, "approver@example.test");
  assert.equal(update.aiApprovedAt, "2026-08-28T20:30:00.000Z");
  assert.equal(update.aiSourceFilename, "Healing Board Deck.pdf");
  assert.equal(update.attachmentLink, "/uploads/healing-board-deck.pdf");
  assert.match(update.summary, /5 Units Sold/);
  assert.match(update.originalNotes, /Page 3: 5 Units Sold/);
  assert.equal(update.aiMaterialDevelopments.length, 1);
  assert.equal(update.aiMaterialDevelopments[0].sourceEvidence, "5 Units Sold (3 RaaS + 2 DP)");
  assert.equal(update.aiMaterialDevelopments[0].sourcePage, "3");
  assert.equal(update.aiMaterialDevelopments[0].confidence, 95);
  assert.doesNotMatch(JSON.stringify(update), /21\.7M|unverifiedClaims|proposedChanges/);
});

test("approval apply appends verified material developments but ignores structured proposed changes", () => {
  const calls = [];
  const result = applyApprovedAiUpdateProposalToInvestment({
    proposal: createProposal(),
    investment: {
      id: "healing-id",
      company: "Healing Innovations",
      reportUpdates: [{ date: "2026-01-01", type: "Manual Update", summary: "Existing row" }]
    },
    approver: "approver@example.test",
    approvedAt: "2026-08-28T20:30:00.000Z",
    normalizeStructuredRows: (rows) => rows || [],
    updateInvestment: (id, updates) => {
      calls.push({ id, updates });
      return { id, ...updates };
    }
  });

  assert.equal(result.applied, true);
  assert.equal(result.ignoredProposedChanges, 1);
  assert.equal(calls.length, 1);
  assert.equal(calls[0].id, "healing-id");
  assert.equal(calls[0].updates.reportUpdates.length, 2);
  assert.equal(calls[0].updates.reportUpdates[0].aiProposalId, "proposal-123");
  assert.match(calls[0].updates.reportUpdates[0].summary, /5 Units Sold/);
  assert.doesNotMatch(JSON.stringify(calls[0].updates), /21\.7M/);
  assert.equal(calls[0].updates.reportUpdates[1].summary, "Existing row");
});

test("approval apply does not mutate investment when no verified material developments exist", () => {
  const proposal = createProposal();
  proposal.extractedData.materialDevelopments = proposal.extractedData.materialDevelopments.map((item) => ({
    ...item,
    evidenceStatus: "unresolved"
  }));

  const result = applyApprovedAiUpdateProposalToInvestment({
    proposal,
    investment: { id: "healing-id", reportUpdates: [] },
    approver: "approver@example.test",
    approvedAt: "2026-08-28T20:30:00.000Z",
    updateInvestment: () => {
      throw new Error("updateInvestment should not be called");
    },
    normalizeStructuredRows: (rows) => rows || []
  });

  assert.equal(result.applied, false);
  assert.equal(result.appendedReportUpdate, null);
});

test("approval retry uses the report already written for the proposal", () => {
  const proposal = createProposal();
  const date = "2026-08-28T20:30:00.000Z";
  const original = buildApprovedMaterialDevelopmentsReportUpdate(proposal, "first@example.test", date);
  const result = applyApprovedAiUpdateProposalToInvestment({
    proposal,
    investment: { id: "healing-id", reportUpdates: [original] },
    approver: "retry@example.test",
    approvedAt: "2026-08-29T20:30:00.000Z",
    updateInvestment: () => assert.fail("An approval retry should never append a duplicate report.")
  });
  assert.equal(result.applied, true);
  assert.equal(result.appendedReportUpdate.aiApprovedBy, "first@example.test");
  assert.equal(result.appendedReportUpdate.aiApprovedAt, date);
});

test("company overview uses report source date rather than initial record or approval date", () => {
  const { latestInvestorReport } = require("../public/aiUpdateSafety");
  const older = { title: "October report", date: "2026-10-31", aiApprovedAt: "2026-12-30T18:00:00Z" };
  const newer = { title: "November report", date: "2026-12-01", aiSourceDate: "2026-11-30T23:30:00Z" };
  assert.equal(latestInvestorReport([older, newer]), newer);
  assert.equal(latestInvestorReport([{ title: "Invalid date", date: "2026-02-30" }]), null);
});

test("saved report highlights distinguish estimates and include scoped business metrics", () => {
  const { savedInvestorReportHighlights } = require("../public/aiUpdateSafety");
  const report = {
    aiProposalId: "fixture",
    aiSummary: "Old abbreviated summary",
    aiMetrics: [
      { label: "Revenue", value: "1.2M", unit: "USD", role: "estimate", period: "2026", previousValue: "1M", previousUnit: "USD", changePercent: 20 },
      { label: "Revenue", value: "1M", unit: "USD", role: "prior" },
      { label: "Division A revenue", value: "400k", unit: "USD", role: "reported" },
      { label: "Division B ARR", value: "100k", unit: "USD", role: "reported" }
    ],
    aiMaterialDevelopments: [
      { evidenceStatus: "verified", summary: "Added a new customer." },
      { evidenceStatus: "unresolved", summary: "Unsupported claim." }
    ]
  };
  const summary = savedInvestorReportHighlights(report);
  assert.match(summary, /Revenue · 2026 · forecast\/estimate: 1.2M USD \(\+20% from 1M USD\)/);
  assert.match(summary, /Division A revenue: 400k USD/);
  assert.match(summary, /Division B ARR: 100k USD/);
  assert.match(summary, /Added a new customer/);
  assert.doesNotMatch(summary, /Unsupported claim|Old abbreviated summary/);
  assert.equal(savedInvestorReportHighlights({ summary: "Manual note" }), "Manual note");
});
