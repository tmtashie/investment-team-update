const test = require("node:test");
const assert = require("node:assert/strict");
const { selectAiUpdateInboxProposals, normalizeAiUpdateProposalCounts } = require("../public/aiUpdateSafety");
const { createAiUpdateProposalService } = require("../services/aiUpdateProposalService");

test("active inbox shows every pending proposal, no reviewed proposals", () => {
  const pending = Array.from({ length: 35 }, (_, i) => ({ id: String(i), status: "pending" }));
  const reviewed = ["approved", "rejected", "superseded"].map(status => ({ id: status, status }));
  const proposals = [...pending, ...reviewed];
  assert.deepEqual(selectAiUpdateInboxProposals(proposals), pending);
  assert.deepEqual(selectAiUpdateInboxProposals(proposals, true), reviewed);
  assert.deepEqual(selectAiUpdateInboxProposals(null), []);
  assert.deepEqual(selectAiUpdateInboxProposals(reviewed), []);
});

test("dismissal archives one proposal without applying an investment update or re-staging the same source", () => {
  let stored = [
    { id: "dismiss-me", status: "pending", sourceMessageKey: "source-1", opportunityId: "one", createdAt: "2026-12-15" },
    { id: "keep-me", status: "pending", sourceMessageKey: "source-2", opportunityId: "two" },
    { id: "approved", status: "approved" }
  ];
  const service = createAiUpdateProposalService({
    AI_UPDATE_PROPOSALS_FILE: "mock", readJsonFile: () => structuredClone(stored),
    writeJsonFile: (_, value) => { stored = structuredClone(value); }, writeMetadata: () => {},
    normalizeAiUpdateProposal: entry => entry, createBackupSnapshot: () => {},
    applyApprovedAiUpdateProposal: () => { assert.fail("dismissal must never apply a portfolio update"); }
  });
  const dismissed = service.rejectAiUpdateProposal("dismiss-me", "reviewer@example.com");
  assert.equal(dismissed.status, "rejected");
  assert.equal(dismissed.reviewedBy, "reviewer@example.com");
  assert.ok(dismissed.reviewedAt);
  assert.deepEqual(selectAiUpdateInboxProposals(stored).map(item => item.id), ["keep-me"]);
  assert.deepEqual(selectAiUpdateInboxProposals(stored, true).map(item => item.id), ["dismiss-me", "approved"]);
  assert.deepEqual(normalizeAiUpdateProposalCounts({ proposals: stored }), { pending: 1, approved: 1, rejected: 1, superseded: 0 });
  const repeated = service.saveAiUpdateProposal({ ...dismissed, id: "new-id", status: "pending" }, { replacePendingSourceOpportunity: true });
  assert.equal(repeated.id, "dismiss-me");
  assert.equal(repeated.status, "rejected");
  assert.equal(stored.length, 3);
});
