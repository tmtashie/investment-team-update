const test = require("node:test");
const assert = require("node:assert/strict");
const {
  attachmentHash,
  createAiEmailIntakeService,
  hasAutomatedExplicitInvestmentMatch,
  isMeaningfulBody,
  normalizeEmailBody,
  previewMessageEligibility
} = require("../services/aiEmailIntakeService");
const { createAiUpdateAnalysisService } = require("../services/aiUpdateAnalysisService");
const { createAiEmailIntakeStateService } = require("../services/aiEmailIntakeStateService");
const { createAiUpdateProposalService } = require("../services/aiUpdateProposalService");
const { createNewDealAnalysisService } = require("../services/newDealAnalysisService");
const {
  formatAiUpdateProposalSummary,
  formatDealClaimValue,
  getDisplayDealClaimItems,
  normalizeAiUpdateProposalCounts
} = require("../public/aiUpdateSafety");
const bepFixture = require("./fixtures/bep-multi-opportunity.json");
const bepLegacyFiveProposals = require("./fixtures/bep-legacy-five-proposals.json");

const PDF_BYTES = Buffer.from("%PDF-1.4\nmock pdf\n").toString("base64");

function createMemoryStateService(initial = []) {
  let stored = initial;
  return {
    service: createAiEmailIntakeStateService({
      STATE_FILE: "state.json",
      readJsonFile: () => stored,
      writeJsonFile: (file, value) => {
        stored = value;
      }
    }),
    getStored: () => stored
  };
}

function createMessage(overrides = {}) {
  return {
    id: "graph-message-1",
    internetMessageId: "<graph-message-1@example.test>",
    conversationId: "conversation-1",
    mailbox: "updates@example.test",
    folderId: "folder-1",
    folderName: "AI Investment Updates",
    subject: "Healing Innovations quarterly update",
    sender: "trusted@example.test",
    receivedDateTime: "2026-08-28T12:00:00Z",
    bodyContentType: "html",
    body: "<p>Healing Innovations quarterly investor update with customer pipeline, units sold, cash runway, revenue commentary, product development milestones, operational risks, and board-level financial updates for Beaman Ventures.</p>",
    bodyPreview: "",
    attachments: [],
    pdfAttachments: [],
    skippedAttachments: [],
    unresolvedAttachments: [],
    ...overrides
  };
}

function createHarness({
  messages = [createMessage()],
  initialState = [],
  hasAnySourceProposal = () => false,
  analysisFactory,
  analyzePotentialNewDeal,
  analyzePotentialNewDeals,
  exactMessage,
  extractPdfTextFromUpload,
  saveAiUpdateProposal,
  sourceProposalSnapshot,
  reconcilePendingSourceOpportunities,
  allowedSenders = "",
  allowedDomains = "",
  senderInvestmentScopes = "",
  sharedAdvisorSenders = "",
  filterInvestmentsForUser = rows => rows,
  investments = [
    { id: "healing-id", company: "Healing Innovations", owningEntity: "Beaman Ventures" }
  ]
} = {}) {
  const savedProposals = [];
  const analyzeCalls = [];
  const finalizeCalls = [];
  const safetyCalls = [];
  const uploads = [];
  const { service: stateService, getStored } = createMemoryStateService(initialState);
  const graphMailService = {
    isConfigured: () => true,
    fetchIntakeMessages: async () => ({
      mailbox: "updates@example.test",
      folder: { id: "folder-1", displayName: "AI Investment Updates" },
      messages
    }),
    fetchIntakeMessageById: exactMessage ? async () => exactMessage : undefined
  };
  const saveProposal = saveAiUpdateProposal || ((proposal) => {
    const saved = { ...proposal, id: `proposal-${savedProposals.length + 1}` };
    savedProposals.push(saved);
    return saved;
  });
  const service = createAiEmailIntakeService({
    graphMailService,
    stateService,
    analyzeInvestmentUpdate: async ({ source, investments, entities }) => {
      analyzeCalls.push({ source, investments, entities });
      const analysis = analysisFactory
        ? await analysisFactory({ source, investments, entities })
        : {
            investmentMatch: {
              investmentId: "healing-id",
              investmentName: "Healing Innovations",
              confidence: 96,
              reason: "Exact source body match for 'Healing Innovations'."
            },
            deterministicEvidence: {
              investmentId: "healing-id",
              types: ["sourceBody"]
            },
            entityMatch: {
              entityId: "beaman-ventures",
              entityName: "Beaman Ventures",
              confidence: 100,
              reason: "Source names Beaman Ventures."
            },
            extractedFacts: [],
            proposedChanges: [],
            materialDevelopments: [
              {
                summary: "Total Units Sold: 57 (+5).",
                evidenceStatus: "verified",
                sourceEvidence: "Total Units Sold: 57 (+5)",
                confidence: 95
              }
            ],
            unverifiedClaims: [],
            warnings: [],
            whatChanged: ["Total Units Sold: 57 (+5)."]
          };
      return { source, analysis };
    },
    analyzePotentialNewDeal,
    analyzePotentialNewDeals,
    extractPdfTextFromUpload: extractPdfTextFromUpload || (async ({ filename, fileData }) => ({
      filename,
      buffer: Buffer.from(fileData, "base64"),
      pageCount: 1,
      pages: [{ pageNumber: 1, text: "Healing Innovations Total Units Sold: 57 (+5)." }],
      combinedText: "Healing Innovations Total Units Sold: 57 (+5).",
      diagnostics: { extractionMethod: "mock" }
    })),
    finalizeAnalysisForResponse: (analysis) => {
      finalizeCalls.push(analysis);
      return { ...analysis, finalized: true };
    },
    enforceProposalSafetyInvariant: (proposal) => {
      safetyCalls.push(proposal);
      return { ...proposal, safetyChecked: true };
    },
    saveAiUpdateProposal: saveProposal,
    sourceProposalSnapshot: sourceProposalSnapshot || (() => []),
    hasAnySourceProposal,
    reconcilePendingSourceOpportunities: reconcilePendingSourceOpportunities || (({ canonicalEntries }) => ({
      proposals: canonicalEntries.map((proposal) => saveProposal(proposal)),
      supersededProposals: []
    })),
    readInvestments: () => investments,
    filterInvestmentsForUser,
    entities: [{ id: "beaman-ventures", name: "Beaman Ventures" }],
    canViewEntity: () => true,
    saveUpload: ({ filename, buffer, uploadedAt }) => {
      const document = {
        id: `doc-${uploads.length + 1}`,
        name: filename,
        url: `/uploads/${filename}`,
        storedName: filename,
        uploadedAt,
        size: buffer.length
      };
      uploads.push(document);
      return document;
    },
    allowedSenders,
    allowedDomains,
    senderInvestmentScopes,
    sharedAdvisorSenders
  });

  return {
    analyzeCalls,
    finalizeCalls,
    getStored,
    safetyCalls,
    savedProposals,
    service,
    uploads
  };
}

test("email body intake normalizes HTML and uses the existing AI analysis and proposal safety pipeline", async () => {
  const harness = createHarness();

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.checked, 1);
  assert.equal(result.processed, 1);
  assert.equal(result.proposalsCreated, 1);
  assert.equal(harness.analyzeCalls.length, 1);
  assert.equal(harness.analyzeCalls[0].source.sourceType, "Email");
  assert.match(harness.analyzeCalls[0].source.sourceText, /Healing Innovations quarterly investor update/);
  assert.equal(harness.finalizeCalls.length, 1);
  assert.equal(harness.safetyCalls.length, 1);
  assert.equal(harness.savedProposals[0].status, "pending");
  assert.equal(harness.savedProposals[0].safetyChecked, true);
  assert.equal(harness.savedProposals[0].sourceType, "Email");
  assert.equal(harness.savedProposals[0].investmentId, "healing-id");
  assert.deepEqual(harness.getStored()[0].proposalIds, ["proposal-1"]);
});

test("PDF attachment intake extracts text and creates one pending proposal per PDF", async () => {
  const message = createMessage({
    body: "Please see the attached board materials.",
    pdfAttachments: [
      { id: "pdf-1", name: "Board Deck A.pdf", contentType: "application/pdf", contentBytes: PDF_BYTES },
      { id: "pdf-2", name: "Board Deck B.pdf", contentType: "application/pdf", contentBytes: Buffer.from("second pdf").toString("base64") }
    ]
  });
  const harness = createHarness({ messages: [message] });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.checked, 1);
  assert.equal(result.processed, 1);
  assert.equal(result.proposalsCreated, 2);
  assert.deepEqual(harness.analyzeCalls.map((call) => call.source.sourceType), ["PDF", "PDF"]);
  assert.deepEqual(harness.savedProposals.map((proposal) => proposal.sourceType), ["PDF", "PDF"]);
  assert.equal(harness.savedProposals[0].documents.length, 1);
  assert.equal(harness.uploads.length, 2);
  assert.equal(harness.getStored()[0].attachmentHashes.length, 2);
});

test("repeated checks do not duplicate an already processed message", async () => {
  const harness = createHarness();

  const first = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  const second = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(first.proposalsCreated, 1);
  assert.equal(second.proposalsCreated, 0);
  assert.equal(second.skipped, 1);
  assert.equal(second.results[0].reason, "Duplicate message already processed.");
  assert.equal(harness.savedProposals.length, 1);
});

test("duplicate PDF attachment hashes are skipped across messages", async () => {
  const messages = [
    createMessage({
      id: "message-1",
      internetMessageId: "<message-1@example.test>",
      body: "Please see attached.",
      pdfAttachments: [{ id: "pdf-1", name: "Deck.pdf", contentType: "application/pdf", contentBytes: PDF_BYTES }]
    }),
    createMessage({
      id: "message-2",
      internetMessageId: "<message-2@example.test>",
      body: "Please see attached.",
      pdfAttachments: [{ id: "pdf-2", name: "Deck Copy.pdf", contentType: "application/pdf", contentBytes: PDF_BYTES }]
    })
  ];
  const harness = createHarness({ messages });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.checked, 2);
  assert.equal(result.proposalsCreated, 1);
  assert.equal(result.results[1].status, "skipped");
  assert.match(result.results[1].reason, /Duplicate PDF attachment already processed/);
  assert.equal(harness.savedProposals.length, 1);
});

test("unsupported and inline attachments are skipped without blocking PDF processing", async () => {
  const message = createMessage({
    body: "Please see attached.",
    skippedAttachments: [
      { name: "logo.png", reason: "Inline attachment ignored." },
      { name: "notes.docx", reason: "Unsupported attachment type." }
    ],
    pdfAttachments: [{ id: "pdf-1", name: "Board Deck.pdf", contentType: "application/pdf", contentBytes: PDF_BYTES }]
  });
  const harness = createHarness({ messages: [message] });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.proposalsCreated, 1);
  assert.equal(result.results[0].children.filter((child) => child.status === "skipped").length, 3);
  assert.equal(harness.savedProposals.length, 1);
});

test("unmatched analysis is recorded as skipped instead of guessing an investment", async () => {
  const harness = createHarness({
    analysisFactory: () => ({
      investmentMatch: null,
      entityMatch: null,
      extractedFacts: [],
      proposedChanges: [],
      materialDevelopments: [],
      unverifiedClaims: [],
      warnings: ["No trusted investment match."],
      whatChanged: ["No verified portfolio changes identified from this document."]
    })
  });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.proposalsCreated, 0);
  assert.equal(result.skipped, 1);
  assert.match(result.results[0].reason, /No safely matched actionable analysis/);
  assert.equal(harness.savedProposals.length, 0);
  assert.equal(harness.getStored()[0].status, "skipped");
  assert.equal(harness.getStored()[0].analysisAudits.length, 1);
  assert.equal(harness.getStored()[0].analysisAudits[0].explicitMatch, false);
  assert.equal(harness.getStored()[0].analysisAudits[0].shouldCreateProposal, false);
});

test("automated explicit-match helper requires trusted evidence for the final investment", () => {
  assert.equal(
    hasAutomatedExplicitInvestmentMatch({
      investmentMatch: {
        investmentId: "healing-id",
        reason: "Model guessed from general update language."
      },
      warnings: ["Best match lacks explicit portfolio-name or alias evidence; confirm before creating a proposal."]
    }),
    false
  );
  assert.equal(
    hasAutomatedExplicitInvestmentMatch({
      investmentMatch: {
        investmentId: "finsync-id",
        reason: "Exact subject match for 'FINSYNC'. Sender domain 'finsync' supports 'FINSYNC'."
      },
      deterministicEvidence: {
        investmentId: "finsync-id",
        types: ["subject", "senderDomain"]
      },
      warnings: []
    }),
    true
  );
  assert.equal(
    hasAutomatedExplicitInvestmentMatch({
      investmentMatch: {
        investmentId: "healing-id",
        reason: "Model selected Healing Innovations."
      },
      deterministicEvidence: {
        investmentId: "finsync-id",
        types: ["subject", "senderDomain"]
      },
      warnings: []
    }),
    false
  );
});

test("automated explicit-match helper does not trust model-authored reason text", () => {
  assert.equal(
    hasAutomatedExplicitInvestmentMatch({
      investmentMatch: {
        investmentId: "healing-id",
        reason: "Exact source body match for 'Healing Innovations'."
      },
      candidates: [
        {
          investmentId: "healing-id",
          reason: "Sender domain 'healing' supports 'Healing Innovations'."
        }
      ],
      warnings: []
    }),
    false
  );
});

test("automated email intake rejects semantic-only model matches even at confidence 84", async () => {
  const harness = createHarness({
    analysisFactory: () => ({
      investmentMatch: {
        investmentId: "healing-id",
        investmentName: "Healing Innovations",
        confidence: 84,
        reason: "Some content seemed related to this investment."
      },
      entityMatch: {
        entityId: "Beaman Ventures",
        entityName: "Beaman Ventures",
        confidence: 90,
        reason: "Matched from the selected investment's owning entity."
      },
      candidates: [],
      extractedFacts: [
        {
          field: "monthly recurring revenue",
          value: "$3.0 million",
          evidenceStatus: "verified"
        }
      ],
      proposedChanges: [],
      materialDevelopments: [],
      unverifiedClaims: [],
      warnings: ["Best match lacks explicit portfolio-name or alias evidence; confirm before creating a proposal."],
      whatChanged: ["Monthly recurring revenue was $3.0 million."]
    })
  });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.proposalsCreated, 0);
  assert.equal(result.skipped, 1);
  assert.match(result.results[0].reason, /requires explicit investment name/);
  assert.equal(harness.savedProposals.length, 0);
  assert.equal(harness.safetyCalls.length, 0);
  assert.equal(harness.getStored()[0].status, "skipped");
  assert.equal(harness.getStored()[0].analysisAudits.length, 1);
  assert.equal(harness.getStored()[0].analysisAudits[0].finalMatchedInvestmentId, "healing-id");
  assert.equal(harness.getStored()[0].analysisAudits[0].finalMatchedInvestmentName, "Healing Innovations");
  assert.equal(harness.getStored()[0].analysisAudits[0].explicitMatch, false);
  assert.equal(harness.getStored()[0].analysisAudits[0].shouldCreateProposal, true);
  assert.equal(harness.getStored()[0].analysisAudits[0].counts.extractedFacts, 1);
  assert.match(harness.getStored()[0].analysisAudits[0].skipReason, /requires explicit investment name/);
});

test("house-domain-only model match cannot pass automated proposal eligibility", async () => {
  const analysisService = createAiUpdateAnalysisService({
    normalizeEntityName: (value) => String(value || "").trim(),
    houseDomains: "beamanventures.com",
    callModel: async () => ({
      investmentMatch: {
        investmentId: "company-ventures",
        investmentName: "Company Ventures",
        confidence: 78,
        reason: "Sender domain 'beamanventures' supports 'Company Ventures'."
      },
      entityMatch: {},
      extractedFacts: [{ field: "company", value: "CHRP", sourceEvidence: "CHRP introduction" }],
      materialDevelopments: [],
      proposedChanges: [],
      warnings: [],
      unresolved: [],
      whatChanged: []
    })
  });

  const result = await analysisService.analyzeInvestmentUpdate({
    source: {
      sourceType: "Email",
      sender: "tyler@beamanventures.com",
      subject: "Test CHRP",
      sourceText: "CHRP introduction and investment opportunity."
    },
    investments: [{ id: "company-ventures", company: "Company Ventures", entity: "Beaman Ventures" }],
    entities: ["Beaman Ventures"]
  });

  assert.equal(result.analysis.candidates.length, 0);
  assert.equal(hasAutomatedExplicitInvestmentMatch(result.analysis), false);
  assert.equal(result.analysis.warnings.some((warning) => /lacks explicit/i.test(String(warning))), true);
});

test("valid deterministic FINSYNC match with no actionable content stores safe skipped audit", async () => {
  const message = createMessage({
    subject: "HIGHLY CONFIDENTIAL: FINSYNC August Update",
    sender: "tuckermathis@finsync.com",
    body: "FINSYNC August update discusses strategy and context but no verified actionable portfolio facts. client_secret=do-not-store raw confidential body marker."
  });
  const harness = createHarness({
    messages: [message],
    investments: [
      { id: "finsync-id", company: "FINSYNC", entity: "Beaman Ventures", investmentAliases: ["FINSYNC", "finsync"] }
    ],
    analysisFactory: () => ({
      investmentMatch: {
        investmentId: "finsync-id",
        investmentName: "FINSYNC",
        confidence: 98,
        reason: "Exact subject match for 'FINSYNC'. Sender domain 'finsync' supports 'FINSYNC'."
      },
      deterministicEvidence: {
        investmentId: "finsync-id",
        types: ["subject", "senderDomain"]
      },
      entityMatch: {
        entityId: "Beaman Ventures",
        entityName: "Beaman Ventures",
        confidence: 100,
        reason: "Matched from the selected investment's owning entity."
      },
      candidates: [
        {
          investmentId: "finsync-id",
          investmentName: "FINSYNC",
          confidence: 98,
          reason: "Exact subject match for 'FINSYNC'. Sender domain 'finsync' supports 'FINSYNC'."
        }
      ],
      extractedFacts: [],
      proposedChanges: [],
      materialDevelopments: [],
      unverifiedClaims: [],
      warnings: [],
      unresolved: [],
      whatChanged: ["No verified portfolio changes identified from this document."]
    })
  });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  const stored = harness.getStored()[0];
  const audit = stored.analysisAudits[0];
  const serializedState = JSON.stringify(stored);

  assert.equal(result.proposalsCreated, 0);
  assert.equal(result.skipped, 1);
  assert.equal(harness.savedProposals.length, 0);
  assert.equal(stored.status, "skipped");
  assert.equal(audit.finalMatchedInvestmentId, "finsync-id");
  assert.equal(audit.finalMatchedInvestmentName, "FINSYNC");
  assert.equal(audit.matchedEntity, "Beaman Ventures");
  assert.equal(audit.matchConfidence, 98);
  assert.equal(audit.explicitMatch, true);
  assert.deepEqual(audit.deterministicEvidenceTypes, ["subject", "senderDomain"]);
  assert.equal(audit.shouldCreateProposal, false);
  assert.equal(audit.counts.extractedFacts, 0);
  assert.equal(audit.counts.materialDevelopments, 0);
  assert.equal(audit.counts.proposedChanges, 0);
  assert.equal(audit.counts.unverifiedClaims, 0);
  assert.match(audit.skipReason, /No safely matched actionable analysis/);
  assert.doesNotMatch(serializedState, /do-not-store|raw confidential body marker|client_secret/);
});

test("automated FINSYNC email cannot create a Healing proposal when FINSYNC is absent", async () => {
  const message = createMessage({
    subject: "HIGHLY CONFIDENTIAL: FINSYNC August Update",
    sender: "tuckermathis@finsync.com",
    body: "FINSYNC August investor update includes customer growth, monthly recurring revenue, sales pipeline, capital planning, product milestones, and operational risks for the quarter."
  });
  const harness = createHarness({
    messages: [message],
    investments: [
      { id: "healing-id", company: "Healing Innovations", owningEntity: "Beaman Ventures" }
    ],
    analysisFactory: () => ({
      investmentMatch: {
        investmentId: "healing-id",
        investmentName: "Healing Innovations",
        confidence: 84,
        reason: "Some content pertains to potential strategic discussions."
      },
      entityMatch: { entityId: "Beaman Ventures", entityName: "Beaman Ventures", confidence: 90 },
      candidates: [],
      extractedFacts: [
        { field: "monthly recurring revenue", value: "$3.0 million", evidenceStatus: "verified" }
      ],
      proposedChanges: [],
      materialDevelopments: [],
      unverifiedClaims: [],
      warnings: ["Best match lacks explicit portfolio-name or alias evidence; confirm before creating a proposal."],
      whatChanged: ["No verified portfolio changes identified from this document."]
    })
  });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.proposalsCreated, 0);
  assert.equal(harness.savedProposals.some((proposal) => proposal.investmentId === "healing-id"), false);
  assert.equal(result.results[0].status, "skipped");
});

test("automated email intake accepts a valid deterministic explicit match", async () => {
  const harness = createHarness({
    analysisFactory: () => ({
      investmentMatch: {
        investmentId: "finsync-id",
        investmentName: "FINSYNC",
        confidence: 98,
        reason: "Exact subject match for 'FINSYNC'. Sender domain 'finsync' supports 'FINSYNC'."
      },
      deterministicEvidence: {
        investmentId: "finsync-id",
        types: ["subject", "senderDomain"]
      },
      entityMatch: {
        entityId: "Beaman Ventures",
        entityName: "Beaman Ventures",
        confidence: 100,
        reason: "Matched from the selected investment's owning entity."
      },
      candidates: [
        {
          investmentId: "finsync-id",
          investmentName: "FINSYNC",
          confidence: 98,
          reason: "Exact subject match for 'FINSYNC'. Sender domain 'finsync' supports 'FINSYNC'."
        }
      ],
      extractedFacts: [
        { field: "monthly recurring revenue", value: "$3.0 million", evidenceStatus: "verified" }
      ],
      proposedChanges: [],
      materialDevelopments: [],
      unverifiedClaims: [],
      warnings: [],
      whatChanged: ["Monthly recurring revenue was $3.0 million."]
    }),
    investments: [
      { id: "finsync-id", company: "FINSYNC", owningEntity: "Beaman Ventures", investmentAliases: ["finsync"] },
      { id: "healing-id", company: "Healing Innovations", owningEntity: "Beaman Ventures" }
    ]
  });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.proposalsCreated, 1);
  assert.equal(harness.savedProposals[0].investmentId, "finsync-id");
  assert.equal(harness.savedProposals[0].status, "pending");
  assert.deepEqual(harness.getStored()[0].analysisAudits, []);
});

test("automated email intake creates a pending proposal when email-body facts survive strict verification", async () => {
  const sourceText =
    "FINSYNC update. Based on results through July, we are now at approximately 62,824 customers and $3.0 million in monthly recurring revenue.";
  const message = createMessage({
    subject: "HIGHLY CONFIDENTIAL: FINSYNC August Update",
    sender: "tuckermathis@finsync.com",
    body: sourceText
  });
  const investmentRows = [
    { id: "finsync-id", company: "FINSYNC", entity: "Beaman Ventures", investmentAliases: ["FINSYNC", "finsync"] }
  ];
  const analysisService = createAiUpdateAnalysisService({
    normalizeEntityName: (value) => String(value || "").trim(),
    getNow: () => new Date("2026-09-02T12:00:00.000Z"),
    callModel: async () => ({
      investmentMatch: {
        investmentId: "finsync-id",
        investmentName: "FINSYNC",
        confidence: 84,
        reason: "Model did not extract the operating metrics."
      },
      entityMatch: {},
      extractedFacts: [
        {
          field: "revenue",
          value: "21.7M",
          sourceEvidence: "revenue was 21.7M",
          confidence: 97
        }
      ],
      materialDevelopments: [],
      proposedChanges: [
        {
          field: "revenue",
          proposedValue: "21.7M",
          sourceEvidence: "revenue was 21.7M",
          confidence: 97
        }
      ],
      warnings: [],
      unresolved: [],
      whatChanged: ["Revenue increased to 21.7M."]
    })
  });
  const beforeRows = JSON.stringify(investmentRows);
  const harness = createHarness({
    messages: [message],
    investments: investmentRows,
    analysisFactory: null
  });
  harness.service.checkForNewEmails = createAiEmailIntakeService({
    graphMailService: {
      isConfigured: () => true,
      fetchIntakeMessages: async () => ({
        mailbox: "updates@example.test",
        folder: { id: "folder-1", displayName: "AI Investment Updates" },
        messages: [message]
      })
    },
    stateService: createMemoryStateService().service,
    analyzeInvestmentUpdate: analysisService.analyzeInvestmentUpdate,
    extractPdfTextFromUpload: async () => {
      throw new Error("PDF should not be read");
    },
    finalizeAnalysisForResponse: (analysis) => analysis,
    enforceProposalSafetyInvariant: (proposal) => proposal,
    saveAiUpdateProposal: (proposal) => {
      const saved = { ...proposal, id: `proposal-${harness.savedProposals.length + 1}` };
      harness.savedProposals.push(saved);
      return saved;
    },
    readInvestments: () => investmentRows,
    filterInvestmentsForUser: (investments) => investments,
    entities: ["Beaman Ventures"],
    canViewEntity: () => true
  }).checkForNewEmails;

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  const proposal = harness.savedProposals[0];

  assert.equal(result.proposalsCreated, 1);
  assert.equal(proposal.investmentId, "finsync-id");
  assert.equal(proposal.status, "pending");
  assert.equal(proposal.extractedData.facts.some((fact) => fact.field === "customerCount" && fact.evidenceStatus === "verified"), true);
  assert.equal(proposal.extractedData.facts.some((fact) => fact.field === "monthly recurring revenue" && fact.evidenceStatus === "verified"), true);
  assert.equal(proposal.extractedData.facts.some((fact) => fact.field === "revenue" && String(fact.value).includes("21.7")), false);
  assert.equal(proposal.proposedChanges.length, 0);
  assert.doesNotMatch(JSON.stringify(proposal), /Revenue increased to 21\.7M/);
  assert.equal(JSON.stringify(investmentRows), beforeRows);
});

test("one corrupt PDF does not stop later messages from processing", async () => {
  const messages = [
    createMessage({
      id: "bad-message",
      internetMessageId: "<bad-message@example.test>",
      body: "Please see attached.",
      pdfAttachments: [{ id: "bad-pdf", name: "Broken.pdf", contentType: "application/pdf", contentBytes: PDF_BYTES }]
    }),
    createMessage({
      id: "good-message",
      internetMessageId: "<good-message@example.test>"
    })
  ];
  const harness = createHarness({
    messages,
    extractPdfTextFromUpload: async ({ filename, fileData }) => {
      if (filename === "Broken.pdf") {
        throw new Error("PDF parse failed.");
      }
      return {
        filename,
        buffer: Buffer.from(fileData, "base64"),
        pageCount: 1,
        pages: [],
        combinedText: "Parsed PDF text",
        diagnostics: {}
      };
    }
  });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.checked, 2);
  assert.equal(result.failed, 1);
  assert.equal(result.processed, 1);
  assert.equal(result.proposalsCreated, 1);
});

test("sender allowlists skip unauthorized mail before analysis", async () => {
  const harness = createHarness({ allowedDomains: "approved.example" });

  const result = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.checked, 1);
  assert.equal(result.skipped, 1);
  assert.equal(result.results[0].reason, "Sender is outside the configured intake allowlist.");
  assert.equal(harness.analyzeCalls.length, 0);
  assert.equal(harness.savedProposals.length, 0);
});

test("Graph run failures return a safe failed summary without tokens or secrets", async () => {
  const { service } = createHarness();
  service.checkForNewEmails = createAiEmailIntakeService({
    graphMailService: {
      isConfigured: () => true,
      fetchIntakeMessages: async () => {
        throw new Error("Microsoft Graph request failed.");
      }
    },
    stateService: createMemoryStateService().service,
    analyzeInvestmentUpdate: async () => {
      throw new Error("should not analyze");
    },
    extractPdfTextFromUpload: async () => {
      throw new Error("should not extract");
    },
    finalizeAnalysisForResponse: (analysis) => analysis,
    enforceProposalSafetyInvariant: (proposal) => proposal,
    saveAiUpdateProposal: (proposal) => proposal,
    readInvestments: () => [],
    filterInvestmentsForUser: (investments) => investments
  }).checkForNewEmails;

  const result = await service.checkForNewEmails({ user: { email: "editor@example.test" } });

  assert.equal(result.checked, 0);
  assert.equal(result.failed, 1);
  assert.equal(result.proposalsCreated, 0);
  assert.match(result.error, /Microsoft Graph request failed/);
  assert.doesNotMatch(JSON.stringify(result), /access_token|client_secret|token-value/);
});

test("email body normalization strips obvious markup, signatures, and quoted thread", () => {
  const text = normalizeEmailBody({
    bodyContentType: "html",
    body: "<div>Healing update &amp; customer pipeline.</div><div>-- </div><div>Signature</div><div>From: old thread</div>"
  });

  assert.equal(text, "Healing update & customer pipeline.");
  assert.equal(isMeaningfulBody("Please see attached."), false);
  assert.equal(
    isMeaningfulBody("Healing Innovations quarterly update includes revenue, customer pipeline, units sold, cash runway, investor update, milestones, and board-level financial risks."),
    true
  );
});

test("attachment hash is stable for dedupe", () => {
  assert.equal(attachmentHash(PDF_BYTES), attachmentHash(PDF_BYTES));
  assert.notEqual(attachmentHash(PDF_BYTES), attachmentHash(Buffer.from("different").toString("base64")));
});

test("attachment hash includes content beyond the former 20 MiB base64 cutoff", () => {
  const commonPrefix = "A".repeat(20 * 1024 * 1024);

  assert.notEqual(
    attachmentHash(`${commonPrefix}AAAA`),
    attachmentHash(`${commonPrefix}BBBB`)
  );
});

test("potential new deal creates one pending proposal with preserved and unresolved attachments", async () => {
  const message = createMessage({
    subject: "NewCo seed opportunity",
    bodyContentType: "text",
    body: "NewCo is raising $5 million. Beaman Ventures proposed check size is $250,000.",
    attachments: [{
      id: "deck", name: "NewCo Deck.pdf", contentType: "application/pdf", size: 18,
      contentBytes: PDF_BYTES, isPdf: true, preservationStatus: "preserved"
    }],
    pdfAttachments: [{ id: "deck", name: "NewCo Deck.pdf", contentType: "application/pdf", contentBytes: PDF_BYTES }],
    unresolvedAttachments: [{ id: "model", name: "Model.pages", reason: "Unsupported attachment type was not parsed or downloaded." }]
  });
  const harness = createHarness({
    messages: [message],
    investments: [],
    analyzePotentialNewDeal: async () => ({
      route: "new-deal",
      analysis: {
        classificationReason: "Inbound financing opportunity.",
        opportunityFingerprint: "fingerprint-newco",
        matchResult: { status: "no-match", confidence: 0, reason: "No deterministic match.", candidates: [] },
        dealData: {
          companyName: { value: "NewCo", evidenceStatus: "verified", authoritativeValue: "NewCo" },
          dealSummary: { value: "Seed opportunity", evidenceStatus: "verified", authoritativeValue: "Seed opportunity" },
          proposedCheckSize: { value: "$250,000", evidenceStatus: "verified", authoritativeValue: "$250,000" }
        }
      }
    })
  });
  const first = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  const second = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  assert.equal(first.proposalsCreated, 1);
  assert.equal(second.proposalsCreated, 0);
  assert.equal(harness.savedProposals.length, 1);
  assert.equal(harness.savedProposals[0].proposalType, "new-deal");
  assert.equal(harness.savedProposals[0].documents.length, 2);
  assert.equal(harness.savedProposals[0].documents[0].storedName, "NewCo Deck.pdf");
  assert.equal(harness.savedProposals[0].documents[1].preservationStatus, "unresolved");
});

test("one sanitized source email creates three idempotent proposals with partitioned attachments", async () => {
  const names = ["BEP Core Fund VIII", "Project Pure", "Project Care"];
  const message = createMessage({
    subject: "BEP background and teasers",
    bodyContentType: "text",
    body: "BEP Core Fund VIII fundraising is closed. Project Pure is oversubscribed. Project Care is under LOI.",
    attachments: names.map((name, index) => ({ id: `attachment-${index + 1}`, name: `${name}.pdf`, contentType: "application/pdf", size: 18, contentBytes: Buffer.from(name).toString("base64"), isPdf: true })),
    pdfAttachments: names.map((name, index) => ({ id: `attachment-${index + 1}`, name: `${name}.pdf`, contentType: "application/pdf", contentBytes: Buffer.from(name).toString("base64") }))
  });
  const harness = createHarness({
    messages: [message],
    investments: [],
    extractPdfTextFromUpload: async ({ filename, fileData }) => ({ filename, buffer: Buffer.from(fileData, "base64"), pageCount: 1, pages: [], combinedText: filename, diagnostics: {} }),
    analyzePotentialNewDeals: async ({ source }) => source.attachments.map((attachment, index) => ({
      opportunity: { name: names[index], opportunityId: `opportunity-${index + 1}`, attachmentIds: [attachment.id] },
      source: { ...source, filename: attachment.name, sourceText: attachment.text },
      result: {
        route: "new-deal",
        analysis: {
          classificationReason: "Separately reviewable opportunity.",
          opportunityFingerprint: `fingerprint-${index + 1}`,
          matchResult: { status: "no-match", confidence: 0, reason: "No deterministic match.", candidates: [] },
          dealData: {
            companyName: { value: names[index], evidenceStatus: "verified", authoritativeValue: names[index] },
            dealSummary: { value: names[index], evidenceStatus: "verified", authoritativeValue: names[index] },
            proposedCheckSize: { value: "", evidenceStatus: "unresolved", authoritativeValue: "" }
          }
        }
      }
    }))
  });

  const first = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  const second = await harness.service.checkForNewEmails({ user: { email: "editor@example.test" } });
  assert.equal(first.proposalsCreated, 3);
  assert.equal(second.proposalsCreated, 0);
  assert.deepEqual(harness.savedProposals.map((proposal) => proposal.opportunityName), names);
  assert.deepEqual(harness.savedProposals.map((proposal) => proposal.documents.map((document) => document.name)), names.map((name) => [`${name}.pdf`]));
  assert.equal(new Set(harness.savedProposals.map((proposal) => `${proposal.sourceMessageKey}:${proposal.opportunityId}`)).size, 3);
  assert.deepEqual(harness.getStored()[0].proposalIds, ["proposal-1", "proposal-2", "proposal-3"]);
});

test("explicit reanalysis fetches the exact preserved source and only stages pending proposals", async () => {
  const names = ["BEP Core Fund VIII", "Project Pure", "Project Care"];
  const exactMessage = createMessage({
    id: "bep-graph-id",
    internetMessageId: "<bep-source@example.test>",
    subject: "BEP background and teasers",
    bodyContentType: "text",
    body: "Core closed. Pure oversubscribed. Care under LOI.",
    attachments: names.map((name, index) => ({ id: `attachment-${index}`, name: `${name}.pdf`, contentType: "application/pdf", size: 10, contentBytes: Buffer.from(name).toString("base64"), isPdf: true })),
    pdfAttachments: names.map((name, index) => ({ id: `attachment-${index}`, name: `${name}.pdf`, contentType: "application/pdf", contentBytes: Buffer.from(name).toString("base64") }))
  });
  const harness = createHarness({
    messages: [],
    exactMessage,
    investments: [],
    extractPdfTextFromUpload: async ({ filename, fileData }) => ({ filename, buffer: Buffer.from(fileData, "base64"), pageCount: 1, pages: [], combinedText: filename, diagnostics: {} }),
    analyzePotentialNewDeals: async ({ source }) => source.attachments.map((attachment, index) => ({
      opportunity: { name: names[index], opportunityId: `opp-${index}`, attachmentIds: [attachment.id] },
      source: { ...source, sourceText: attachment.text },
      result: { route: "new-deal", analysis: { classificationReason: "Opportunity", opportunityFingerprint: `fp-${index}`, matchResult: { status: "no-match", confidence: 0, reason: "No match", candidates: [] }, dealData: { companyName: { value: names[index] }, dealSummary: { value: names[index] }, proposedCheckSize: { value: "", evidenceStatus: "unresolved", authoritativeValue: "" } } } }
    }))
  });
  const result = await harness.service.reanalyzeMessage({
    user: { email: "master@example.test" },
    graphMessageId: "bep-graph-id",
    expectedInternetMessageId: "<bep-source@example.test>"
  });
  assert.equal(result.proposalsCreated, 3);
  assert.deepEqual(harness.savedProposals.map((proposal) => proposal.status), ["pending", "pending", "pending"]);
  assert.deepEqual(harness.getStored()[0].proposalIds, ["proposal-1", "proposal-2", "proposal-3"]);
});

test("reanalysis resolves a tentative short-name match into the same pending investment report despite a changed title", async () => {
  const body = "Xloop investor update: projected annual revenue is $800,000 versus $700,000 last year. No new financing is being offered.";
  const message = createMessage({
    sender: "founder@xloop.example",
    subject: "Xloop investor update",
    bodyContentType: "text",
    body
  });
  const investments = [{ id: "xloop-id", company: "X-Loop", entity: "Beaman Ventures", owningEntity: "Beaman Ventures" }];
  const original = {
    id: "previous-pending",
    proposalType: "new-deal",
    opportunityName: "Xloop portfolio growth",
    opportunityId: "legacy-opportunity-id",
    sourceMessageKey: message.internetMessageId,
    matchResult: { status: "existing-possible", candidates: [{ investmentId: "xloop-id", score: 18 }] },
    dealData: { companyName: { value: "Xloop" } },
    status: "pending",
    createdAt: "2026-08-01T00:00:00Z",
    documents: []
  };
  let stored = [original];
  let generatedId = 0;
  const proposalService = createAiUpdateProposalService({
    AI_UPDATE_PROPOSALS_FILE: "proposals.json",
    readJsonFile: () => stored,
    writeJsonFile: (_file, value) => { stored = value; },
    writeMetadata: () => {},
    normalizeAiUpdateProposal: (value) => ({
      ...value,
      id: value.id || `generated-${++generatedId}`,
      proposalType: value.proposalType || "investment-update",
      documents: value.documents || [],
      dealData: value.dealData || {},
      matchResult: value.matchResult || {}
    }),
    createBackupSnapshot: () => {},
    applyApprovedAiUpdateProposal: () => { throw new Error("Reanalysis must never approve or modify a holding"); }
  });
  const before = JSON.stringify(investments);
  let decompositionCalls = 0;
  const newDealService = createNewDealAnalysisService({ callModel: async () => {
    const name = ["Xloop annual performance", "Xloop projected results", "Xloop operating update"][decompositionCalls++];
    assert.ok(name, "only source decomposition may use the new-deal model");
    return { opportunities: [{ name, attachmentIds: [], emailEvidence: [body], currentStatus: {} }] };
  } });
  const analysisService = createAiUpdateAnalysisService({
    normalizeEntityName: (value) => String(value || "").trim(),
    callModel: async () => ({
      investmentMatch: {},
      entityMatch: {},
      extractedFacts: [{ field: "revenue", value: "$800,000", sourceEvidence: "projected annual revenue is $800,000", confidence: 95 }],
      materialDevelopments: [{ category: "revenue", summary: "Projected annual revenue is $800,000 versus $700,000 last year.", sourceEvidence: "projected annual revenue is $800,000 versus $700,000 last year", confidence: 95 }],
      proposedChanges: []
    })
  });
  const harness = createHarness({
    messages: [],
    exactMessage: message,
    investments,
    analyzePotentialNewDeals: newDealService.analyzePotentialNewDeals,
    analysisFactory: async ({ source, investments, entities }) => (await analysisService.analyzeInvestmentUpdate({
      source, investments, entities: entities.map((entity) => entity.name)
    })).analysis,
    saveAiUpdateProposal: proposalService.saveAiUpdateProposal,
    sourceProposalSnapshot: proposalService.sourceProposalSnapshot,
    reconcilePendingSourceOpportunities: proposalService.reconcilePendingSourceOpportunities
  });
  const result = await harness.service.reanalyzeMessage({
    user: { email: "reviewer@example.test" },
    graphMessageId: message.id,
    expectedInternetMessageId: message.internetMessageId
  });
  assert.deepEqual(result.proposalIds, ["previous-pending"]);
  assert.equal(stored.length, 1);
  assert.equal(stored[0].proposalType, "investment-update");
  assert.equal(stored[0].investmentId, "xloop-id");
  assert.equal(stored[0].status, "pending");
  assert.deepEqual(stored[0].dealData, {});
  assert.match(JSON.stringify(stored[0].extractedData), /800,000/);
  const repeated = await harness.service.reanalyzeMessage({
    user: { email: "reviewer@example.test" },
    graphMessageId: message.id,
    expectedInternetMessageId: message.internetMessageId
  });
  assert.deepEqual(repeated.proposalIds, ["previous-pending"]);
  assert.equal(stored.length, 1);
  stored[0].status = "approved";
  const reviewed = JSON.stringify(stored);
  await assert.rejects(harness.service.reanalyzeMessage({
    user: { email: "reviewer@example.test" },
    graphMessageId: message.id,
    expectedInternetMessageId: message.internetMessageId
  }), /reviewed source opportunity cannot be overwritten/);
  assert.equal(JSON.stringify(stored), reviewed);
  assert.equal(JSON.stringify(investments), before);
  assert.equal(decompositionCalls, 0, "direct investor email must remain intact on reanalysis");
});

test("complete BEP reanalysis reconciles five legacy pending siblings to three canonical active proposals", async () => {
  const exactMessage = createMessage({
    id: "bep-graph-id",
    internetMessageId: "<bep-source@example.test>",
    subject: "BEP background and teasers",
    bodyContentType: "text",
    body: bepFixture.emailBody,
    attachments: bepFixture.attachments.map((attachment) => ({
      id: attachment.id,
      name: attachment.name,
      contentType: "application/pdf",
      size: attachment.text.length,
      contentBytes: Buffer.from(attachment.text).toString("base64"),
      isPdf: true
    })),
    pdfAttachments: bepFixture.attachments.map((attachment) => ({
      id: attachment.id,
      name: attachment.name,
      contentType: "application/pdf",
      contentBytes: Buffer.from(attachment.text).toString("base64")
    }))
  });
  const variedDecomposition = {
    opportunities: bepFixture.decomposition.opportunities.map((opportunity) => ({
      ...opportunity,
      name: opportunity.name === "Project Pure"
        ? "Project Pure Co-Investment"
        : opportunity.name === "Project Care" ? "Opportunity: Project Care Co-Invest" : opportunity.name,
      currentStatus: opportunity.name === "BEP Core Fund VIII"
        ? { value: "Active", sourceEvidence: "BEP Core Fund VIII fundraising memo is now close." }
        : opportunity.currentStatus,
      emailEvidence: opportunity.name === "BEP Core Fund VIII" ? [] : opportunity.emailEvidence
    }))
  };
  const modelResponses = [
    bepFixture.decomposition, ...bepFixture.analyses,
    variedDecomposition, ...bepFixture.analyses
  ];
  const analysisService = createNewDealAnalysisService({ callModel: async () => modelResponses.shift() });
  let stored = structuredClone(bepLegacyFiveProposals);
  let generatedId = 0;
  const investments = [];
  const proposalService = createAiUpdateProposalService({
    AI_UPDATE_PROPOSALS_FILE: "proposals.json",
    readJsonFile: () => stored,
    writeJsonFile: (_file, value) => { stored = value; },
    writeMetadata: () => {},
    normalizeAiUpdateProposal: (value) => ({
      id: value.id || `generated-proposal-${++generatedId}`,
      status: value.status || "pending",
      proposalType: value.proposalType || "new-deal",
      documents: value.documents || [],
      opportunityIdentityKeys: value.opportunityIdentityKeys || [],
      ...value
    }),
    createBackupSnapshot: () => {},
    applyApprovedAiUpdateProposal: () => ({ applied: false })
  });
  const harness = createHarness({
    messages: [],
    exactMessage,
    investments,
    analyzePotentialNewDeals: analysisService.analyzePotentialNewDeals,
    extractPdfTextFromUpload: async ({ filename, fileData }) => ({
      filename,
      buffer: Buffer.from(fileData, "base64"),
      pageCount: 1,
      pages: [],
      combinedText: bepFixture.attachments.find((attachment) => attachment.name === filename).text,
      diagnostics: {}
    }),
    saveAiUpdateProposal: proposalService.saveAiUpdateProposal,
    sourceProposalSnapshot: proposalService.sourceProposalSnapshot,
    reconcilePendingSourceOpportunities: proposalService.reconcilePendingSourceOpportunities
  });
  const first = await harness.service.reanalyzeMessage({
    user: { email: "master@example.test" },
    graphMessageId: "bep-graph-id",
    expectedInternetMessageId: "<bep-source@example.test>"
  });
  const second = await harness.service.reanalyzeMessage({
    user: { email: "master@example.test" },
    graphMessageId: "bep-graph-id",
    expectedInternetMessageId: "<bep-source@example.test>"
  });
  assert.equal(stored.length, 5);
  assert.deepEqual(second.proposalIds, first.proposalIds);
  assert.deepEqual(first.proposalIds.sort(), ["bep-core-canonical", "care-canonical", "pure-canonical"]);
  assert.deepEqual(first.supersededProposalIds.sort(), ["care-legacy-alias", "pure-legacy-alias"]);
  assert.deepEqual(second.supersededProposalIds, []);
  const pending = stored.filter((proposal) => proposal.status === "pending");
  const superseded = stored.filter((proposal) => proposal.status === "superseded");
  assert.deepEqual(pending.map((proposal) => proposal.opportunityName).sort(), [
    "BEP Core Fund VIII", "Project Care", "Project Pure"
  ]);
  assert.equal(superseded.length, 2);
  assert.deepEqual(
    superseded.map((proposal) => [proposal.id, proposal.supersededByProposalIds[0]]).sort(),
    [["care-legacy-alias", "care-canonical"], ["pure-legacy-alias", "pure-canonical"]]
  );
  const coreProposal = pending.find((proposal) => proposal.opportunityName === "BEP Core Fund VIII");
  const core = coreProposal.dealData;
  assert.equal(core.stage.authoritativeValue, "Fundraising closed");
  assert.equal(core.stage.sourceEvidence, "The fundraising memo is now close.");
  assert.equal(core.stage.supersededEvidence[0].value, "Active fundraising");
  assert.equal(core.targetFundSize.authoritativeValue, "$350MM");
  assert.equal(core.amountCommitted.authoritativeValue, "$94.5MM");
  assert.equal(core.minimumLpCommitment.authoritativeValue, "$5MM");
  assert.equal(core.historicalTargetDifference.authoritativeValue, "$255.5MM");
  assert.equal(core.historicalTargetDifference.currentAvailability, false);
  assert.deepEqual(core.historicalTargetDifference.derivedFrom.map((item) => item.field), ["targetFundSize", "amountCommitted"]);
  assert.equal(core.amountRemaining.value, "");
  assert.equal(core.amountRemaining.evidenceStatus, "unresolved");
  assert.equal(core.proposedCheckSize.authoritativeValue, "");
  assert.equal(core.proposedCheckSize.evidenceStatus, "unresolved");
  assert.deepEqual(core.deadlines, []);
  assert.deepEqual(core.financingTerms.map((claim) => claim.semanticLabel), [
    "Management fee", "Performance fee/carry", "Fund term"
  ]);
  assert.deepEqual(core.financingTerms.map((claim) => claim.authoritativeValue), [
    "1.75%", "17.5% carried interest above 8% preferred return", "10 years with two one-year extensions"
  ]);
  assert.equal(core.financingTerms.every((claim) => claim.sourceEvidence && claim.evidenceStatus === "verified"), true);
  const visibleCounts = normalizeAiUpdateProposalCounts({ proposals: stored });
  assert.deepEqual(visibleCounts, { pending: 3, approved: 0, rejected: 0, superseded: 2 });
  assert.equal(formatDealClaimValue(coreProposal, "historicalTargetDifference"), "$255.5MM");
  assert.equal(getDisplayDealClaimItems(coreProposal, "historicalTargetDifference")[0].currentAvailability, false);
  assert.equal(formatDealClaimValue(coreProposal, "amountRemaining"), "");
  assert.equal(formatDealClaimValue(coreProposal, "proposedCheckSize"), "");
  assert.match(formatDealClaimValue(coreProposal, "dealSummary"), /target fund size of \$350MM/i);
  assert.match(formatDealClaimValue(coreProposal, "dealSummary"), /fundraising is closed/i);
  assert.equal(formatAiUpdateProposalSummary(coreProposal), formatDealClaimValue(coreProposal, "dealSummary"));
  assert.doesNotMatch([
    "dealSummary", "whatCompanyDoes", "businessModel", "tractionRevenue", "keyInvestmentPoints"
  ].map((field) => formatDealClaimValue(coreProposal, field)).join("\n"), /currently raising|seeking to raise/i);
  assert.deepEqual(getDisplayDealClaimItems(coreProposal, "nextSteps"), []);
  assert.deepEqual(pending.map((proposal) => proposal.documents.map((document) => document.graphAttachmentId)).sort(), [
    ["core-fund-viii"], ["project-care"], ["project-pure"]
  ]);
  assert.equal(harness.uploads.length, 3);
  assert.equal(new Set(stored.map((proposal) => proposal.id)).size, 5);
  assert.deepEqual(harness.getStored()[0].proposalIds.sort(), ["bep-core-canonical", "care-canonical", "pure-canonical"]);
  assert.deepEqual(investments, []);
});

test("read-only intake preview reports allowlist and terminal state without invoking mutation or analysis", async () => {
  const calls = { claim: 0, upsert: 0, analysis: 0, proposals: 0 };
  const service = createAiEmailIntakeService({
    graphMailService: {
      isConfigured: () => true,
      previewIntakeMessages: async () => ({
        mailbox: "updates@example.test",
        folder: { id: "folder-1", displayName: "AI Investment Updates" },
        maxMessagesPerRun: 10,
        limits: { maxMessageBytes: 30, maxRunBytes: 50 },
        messages: [
          {
            graphMessageId: "attainable-graph-id", internetMessageId: "<attainable@example.test>",
            sender: "cleseberg@thesignatry.com", subject: "Attainable Living LLC", receivedDateTime: "2026-09-18T16:00:00Z",
            attachmentCount: 1, attachments: [], projectedMessageAttachmentBytes: 20, projectedRunAttachmentBytesAfterMessage: 20
          },
          {
            graphMessageId: "processed-graph-id", internetMessageId: "<processed@example.test>",
            sender: "founder@portfolio.example", subject: "Processed", receivedDateTime: "2026-09-18T15:00:00Z",
            attachmentCount: 0, attachments: [], projectedMessageAttachmentBytes: 0, projectedRunAttachmentBytesAfterMessage: 20
          }
        ]
      })
    },
    stateService: {
      findByMessage: (message) => message.graphMessageId === "processed-graph-id"
        ? { status: "processed", processedAt: "2026-09-18T15:05:00Z", proposalIds: ["proposal-1"], error: "" }
        : null,
      claimMessage: () => { calls.claim += 1; throw new Error("preview must not claim"); },
      upsertEntry: () => { calls.upsert += 1; throw new Error("preview must not write"); }
    },
    analyzeInvestmentUpdate: async () => { calls.analysis += 1; throw new Error("preview must not analyze"); },
    analyzePotentialNewDeal: async () => { calls.analysis += 1; throw new Error("preview must not analyze"); },
    saveAiUpdateProposal: () => { calls.proposals += 1; throw new Error("preview must not save proposals"); },
    readInvestments: () => [],
    filterInvestmentsForUser: (investments) => investments,
    allowedDomains: "thesignatry.com,portfolio.example"
  });

  const result = await service.previewEmails({ now: new Date("2026-09-18T16:10:00Z") });

  assert.equal(result.messages[0].eligibilityStatus, "eligible");
  assert.equal(result.messages[0].allowlist.domainMatch, true);
  assert.equal(result.messages[0].state.found, false);
  assert.equal(result.messages[1].eligibilityStatus, "already-processed");
  assert.deepEqual(calls, { claim: 0, upsert: 0, analysis: 0, proposals: 0 });
});

test("intake preview explains blocked, reserved, terminal, and retryable state", () => {
  const message = { graphMessageId: "graph-1", internetMessageId: "<message@example.test>" };
  const allowed = { allowed: true };
  const now = new Date("2026-09-18T16:10:00Z");

  assert.equal(previewMessageEligibility({}, null, allowed, now).status, "blocked");
  assert.equal(previewMessageEligibility(message, { status: "processed" }, allowed, now).status, "already-processed");
  assert.equal(previewMessageEligibility(message, { status: "skipped" }, allowed, now).status, "already-skipped");
  assert.equal(previewMessageEligibility(message, {
    status: "reserved", reservedAt: "2026-09-18T16:05:00Z"
  }, allowed, now).status, "reserved");
  assert.equal(previewMessageEligibility(message, {
    status: "reserved", reservedAt: "2026-09-18T15:30:00Z"
  }, allowed, now).status, "eligible");
  assert.equal(previewMessageEligibility(message, { status: "failed" }, allowed, now).status, "eligible");
  assert.equal(previewMessageEligibility(message, null, { allowed: false }, now).status, "skipped");
});



test("a named, domain-corroborated investor report retains parent and business-line evidence in one pending update", async () => {
  const { enforceProposalSafetyInvariant } = require("../services/aiUpdateSafetyBoundary");
  const body = [
    "AcmeArc expects fiscal year revenue of $5.2M versus $4.8M last year.",
    "The Juno product revenue grew from $240K to $960K.",
    "Mira product ARR reached $420K.",
    "Mira product serves 75 schools.",
    "Juno product relaunched its mobile application.",
    "We would appreciate introductions to regional school leaders."
  ].join("\n");
  const message = createMessage({
    sender: "founder@acmearc.example",
    subject: "AcmeArc | Q3 2026 Update (Confidential)",
    bodyContentType: "text",
    body,
    attachments: [], pdfAttachments: []
  });
  const investments = [{ id: "acme-id", company: "AcmeArc", entity: "Beaman Ventures", owningEntity: "Beaman Ventures", officialValue: 100000 }];
  const before = JSON.stringify(investments);
  let decompositionCalls = 0;
  const router = createNewDealAnalysisService({ callModel: async () => {
    decompositionCalls++;
    throw new Error("Direct investor report must not be split");
  } });
  const lines = body.split("\n");
  let analysisCalls = 0;
  const analyzer = createAiUpdateAnalysisService({
    normalizeEntityName: (value) => String(value || "").trim(),
    callModel: async (prompt) => {
      analysisCalls++;
      for (const line of lines) assert.ok(prompt.includes(line), "complete email must reach model");
      assert.match(prompt, /parent-company totals separately from each named subsidiary/);
      return {
        investmentMatch: {}, entityMatch: {},
        extractedFacts: [
          { field: "revenue", value: "$5.2M", unit: "USD", period: "FY 2026", factType: "projected", sourceEvidence: lines[0], confidence: 98 },
          { field: "revenue", value: "$4.8M", unit: "USD", period: "FY 2025", factType: "prior actual", sourceEvidence: lines[0], confidence: 98 },
          { field: "Juno product revenue", value: "$960K", unit: "USD", factType: "actual historical result", sourceEvidence: lines[1], confidence: 98 },
          { field: "Juno product revenue", value: "$240K", unit: "USD", factType: "prior historical result", sourceEvidence: lines[1], confidence: 98 },
          { field: "Mira product ARR", value: "$420K", unit: "USD", sourceEvidence: lines[2], confidence: 98 },
          { field: "Mira product school count", value: "75", sourceEvidence: lines[3], confidence: 98 }
        ],
        materialDevelopments: [
          { category: "product launch", summary: lines[4], sourceEvidence: lines[4], confidence: 98 },
          { category: "investor request", summary: lines[5], sourceEvidence: lines[5], confidence: 98 }
        ],
        proposedChanges: []
      };
    }
  });
  const harness = createHarness({
    messages: [message], investments,
    analyzePotentialNewDeals: router.analyzePotentialNewDeals,
    analysisFactory: async ({ source, investments, entities }) => (await analyzer.analyzeInvestmentUpdate({
      source, investments, entities: entities.map((entity) => entity.name)
    })).analysis
  });
  const progress = [];
  const result = await harness.service.checkForNewEmails({ user: { email: "reviewer@example.test" }, onProgress: value => progress.push(value) });
  assert.deepEqual(progress.map(p => [p.totalMessages, p.completedMessages, p.proposalsCreated]), [[1,0,0],[1,1,1]]);
  assert.equal(decompositionCalls, 0);
  assert.equal(analysisCalls, 1);
  assert.equal(result.proposalsCreated, 1);
  const proposal = enforceProposalSafetyInvariant(harness.savedProposals[0], investments[0]);
  assert.equal(proposal.investmentId, "acme-id");
  assert.equal(proposal.proposalType, "investment-update");
  assert.equal(proposal.status, "pending");
  assert.equal(proposal.extractedData.source.originalTextIsExcerpt, false);
  assert.equal(proposal.extractedData.facts.length, 6);
  assert.equal(proposal.extractedData.materialDevelopments.length, 2);
  assert.deepEqual(proposal.proposedChanges, []);
  assert.match(proposal.summary, /Revenue \(FY 2026\) \[forecast\/estimate\]: \$5\.2M/);
  assert.match(proposal.summary, /Juno product revenue: \$960K.*\+300%/);
  assert.match(proposal.summary, /Mira product ARR: \$420K/);
  assert.match(proposal.summary, /regional school leaders/);
  assert.equal(JSON.stringify(investments), before);
});

test("manual preview, manual intake and scheduled intake supply a scope predicate that excludes unrelated and previously processed sources", async () => {
  const eligible = createMessage({ sender: "trusted@example.test" });
  const processed = createMessage({ id: "processed-id", internetMessageId: "<processed@example.test>", subject: "" });
  const skipped = createMessage({ id: "skipped-id", internetMessageId: "<skipped@example.test>", subject: "" });
  const outsider = createMessage({ id: "outside-id", internetMessageId: "<outside@example.test>", sender: "outside@example.test" });
  let selectionTests = 0;
  const validateSelector = (selectMessage) => {
    assert.equal(typeof selectMessage, "function");
    assert.equal(selectMessage(eligible), true);
    assert.equal(selectMessage(processed), false);
    assert.equal(selectMessage(skipped), false);
    assert.equal(selectMessage(outsider), false);
    selectionTests++;
  };
  const { service: stateService } = createMemoryStateService([{
    graphMessageId: processed.id, internetMessageId: processed.internetMessageId, status: "processed", subject: "Prior portfolio report", proposalIds: ["prior-proposal"]
  }, {
    graphMessageId: skipped.id, internetMessageId: skipped.internetMessageId, status: "skipped", subject: "Prior administrative note", dispositionReason: "Not an investment update."
  }]);
  const response = { mailbox: "updates@example.test", folder: { displayName: "Inbox" }, scannedMessages: 4, scanLimitReached: false, messages: [] };
  const service = createAiEmailIntakeService({
    graphMailService: {
      isConfigured: () => true,
      previewIntakeMessages: async ({ selectMessage }) => { validateSelector(selectMessage); return response; },
      fetchIntakeMessages: async ({ selectMessage }) => { validateSelector(selectMessage); return response; }
    },
    stateService,
    readInvestments: () => [],
    filterInvestmentsForUser: (rows) => rows,
    entities: [],
    canViewEntity: () => true,
    allowedSenders: "trusted@example.test"
  });
  const preview = await service.previewEmails();
  const run = await service.checkForNewEmails({ user: {} });
  const scheduled = await service.checkForNewEmails({ user: {}, since: "2026-10-29T12:00:00.000Z", continuationCursor: "trusted" });
  assert.equal(selectionTests, 3);
  assert.equal(scheduled.checked, 2);
  assert.equal(scheduled.skipped, 2);
  assert.equal(preview.scannedMessages, 4);
  assert.equal(run.scannedMessages, 4);
  assert.equal(run.proposalsCreated, 0);
  assert.equal(run.checked, 2);
  assert.equal(run.skipped, 2);
  assert.equal(run.results[0].subject, "Prior portfolio report");
  assert.deepEqual(run.results[0].proposalIds, ["prior-proposal"]);
  assert.equal(run.results[1].subject, "Prior administrative note");
  assert.match(run.results[1].reason, /Prior outcome: Not an investment update/);
  assert.ok(!run.results.some(row => row.graphMessageId === outsider.id));
});

 test("BV Intelligence skips an attachmentless routine introduction before calling the model and preserves its reason", async () => {
  const body = "Hi Tyler, appreciate the intro. Great to connect. Would you have availability to connect on January 6th? I run a robotics company and a nonprofit.";
  const harness = createHarness({
    messages: [createMessage({subject:"Re: Introduction – Person A & Person B", bodyContentType:"text", body})],
    analyzePotentialNewDeals: async () => { throw new Error("Routine message must not call the model."); }
  });
  const result=await harness.service.checkForNewEmails({user:{}});
  assert.equal(result.skipped,1);
  assert.equal(result.failed,0);
  assert.equal(result.proposalsCreated,0);
  assert.match(result.results[0].reason,/Introduction\/scheduling reply/);
  assert.equal(harness.savedProposals.length,0);
});

test("skipped source recovery stages only a new pending proposal and cannot be repeated", async () => {
  const message = createMessage();
  const prior = { graphMessageId:message.id, internetMessageId:message.internetMessageId, sender:message.sender, subject:message.subject, status:"skipped", processedAt:"2026-08-28T12:05:00Z" };
  const harness = createHarness({messages:[],exactMessage:message,initialState:[prior],allowedSenders:message.sender,
    analyzePotentialNewDeals:async ({source})=>[{opportunity:{name:"Healing Innovations",opportunityId:"healing-update",attachmentIds:[]},source,result:{route:"existing-investment"}}]});
  const request={user:{role:"master-editor",email:"master@example.test"},graphMessageId:message.id,recoverSkipped:true};
  const result=await harness.service.reanalyzeMessage(request);
  assert.equal(result.proposalsCreated,1);
  assert.equal(harness.savedProposals[0].status,"pending");
  assert.equal(harness.getStored()[0].status,"processed");
  await assert.rejects(harness.service.reanalyzeMessage(request),{statusCode:409});
  assert.equal(harness.savedProposals.length,1);
});

test("skipped recovery remains terminal and records rationale if no investment evidence is found", async () => {
  const message=createMessage({subject:"Re: Introduction – Person A & Person B",bodyContentType:"text",body:"Thanks for the intro. Great to connect. Would you have availability to connect on Tuesday?"});
  const harness=createHarness({messages:[],exactMessage:message,initialState:[{graphMessageId:message.id,internetMessageId:message.internetMessageId,sender:message.sender,subject:message.subject,status:"skipped"}],allowedSenders:message.sender,
    analyzePotentialNewDeals:async()=>{throw Error("Routine correspondence should not call the model");}});
  const result=await harness.service.reanalyzeMessage({user:{role:"master-editor"},graphMessageId:message.id,recoverSkipped:true});
  assert.equal(result.status,"skipped");
  assert.equal(result.proposalsCreated,0);
  assert.match(harness.getStored()[0].dispositionReason,/Introduction\/scheduling reply/);
  assert.equal(harness.getStored()[0].status,"skipped");
});
test("skipped recovery refuses an unprivileged editor, an existing proposal, unknown source or mismatched identity", async () => {
  const message=createMessage();
  const state={graphMessageId:message.id,internetMessageId:message.internetMessageId,sender:message.sender,status:"skipped"};
  const request={user:{role:"master-editor"},graphMessageId:message.id,recoverSkipped:true};
  const create=(overrides={})=>createHarness({messages:[],exactMessage:message,initialState:[state],allowedSenders:message.sender, ...overrides});
  await assert.rejects(create().service.reanalyzeMessage({...request,user:{role:"editor"}}),{statusCode:403});
  await assert.rejects(create({hasAnySourceProposal:()=>true}).service.reanalyzeMessage(request),{statusCode:409});
  await assert.rejects(create({initialState:[]}).service.reanalyzeMessage(request),{statusCode:409});
  await assert.rejects(create({exactMessage:{...message,internetMessageId:"different"}}).service.reanalyzeMessage(request),{statusCode:409});
  await assert.rejects(create({initialState:[{...state,proposalIds:["old-proposal"]}]}).service.reanalyzeMessage(request),{statusCode:409});
});

test("scheduled intake without explicit approved addresses does not contact Graph",async()=>{
  const {service:stateService}=createMemoryStateService([]);
  const service=createAiEmailIntakeService({
    graphMailService:{isConfigured:()=>true,fetchIntakeMessages:async()=>{throw Error("Graph must not be contacted");}},
    stateService,readInvestments:()=>[],filterInvestmentsForUser:rows=>rows,entities:[],canViewEntity:()=>true,
    allowedSenders:""
  });
  const result=await service.checkForNewEmails({user:{},since:"2026-10-29T12:00:00Z"});
  assert.equal(result.configured,false);
  assert.match(result.error,/explicit approved sender/);
});

test("a shared advisor uses explicitly named holdings across entities, and competing or inherited evidence is held", async () => {
  const advisor = "advisor@secondholding.test";
  const rows = [{ id: "healing-id", company: "Healing Innovations", entity: "Entity A" },
    { id: "second-id", company: "Second Holding", entity: "Entity B" }];
  const messages = [
    createMessage({sender:advisor}),
    createMessage({sender:advisor,id:"second",internetMessageId:"<second@example.test>",subject:"Second Holding progress report",
      body:"Our Second Holding operations improved this quarter. Total Units Sold: 57 (+5)."}),
    createMessage({sender:advisor,id:"third",internetMessageId:"<third@example.test>",subject:"Re: Second Holding",
      body:"Please call.\nFrom: old@example.test\nSecond Holding Total Units Sold: 57 (+5)."}),
    createMessage({sender:advisor,id:"fourth",internetMessageId:"<fourth@example.test>",subject:"Operating updates",
      body:"Healing Innovations and Second Holding: Total Units Sold: 57 (+5)."})
  ];
  const harness = createHarness({messages,investments:rows,sharedAdvisorSenders:advisor,allowedSenders:advisor,
    analysisFactory: ({ investments }) => ({
      investmentMatch:{ investmentId:investments[0].id, confidence:96 },
      deterministicEvidence:{ investmentId:investments[0].id, types:["sourceBody"] },
      materialDevelopments:[{ summary:"Total Units Sold: 57 (+5).", evidenceStatus:"verified" }]
    })
  });
  const result = await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(result.proposalsCreated,2);
  assert.equal(result.skipped,2);
  assert.deepEqual(harness.savedProposals.map(row=>row.investmentId),["healing-id","second-id"]);
  assert.ok(harness.savedProposals.every(row=>row.status==="pending"));
  assert.equal(harness.analyzeCalls.length,2);
});

test("scoped sender cannot stage an out-of-scope match, hidden competing match or automatic forward", async () => {
  const sender = "operator@example.test";
  const rows = [{ id: "healing-id", company: "Healing Innovations" },
    { id: "other-id", company: "Other Issuer" }];
  const messages = [
    createMessage({sender,subject:"Other Issuer operating update",body:"Other Issuer sold 57 units."}),
    createMessage({sender,id:"mixed",internetMessageId:"<mixed@example.test>",body:"Healing Innovations and Other Issuer sold 57 units."}),
    createMessage({sender,id:"forward",internetMessageId:"<forward@example.test>",subject:"Fwd: Healing Innovations quarterly update"}),
    createMessage({sender,id:"good",internetMessageId:"<good@example.test>"})
  ];
  const harness = createHarness({messages,investments:rows,senderInvestmentScopes:JSON.stringify({[sender]:["healing-id"]}),
    filterInvestmentsForUser: investments => investments.filter(row=>row.id==="healing-id")});
  const result = await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(result.skipped,3);
  assert.equal(result.proposalsCreated,1);
  assert.equal(harness.analyzeCalls.length,1);
  assert.equal(harness.uploads.length,0);
});

test("a shared advisor can supply an issuer in one parsed PDF without a filename-based assignment", async () => {
  const advisor = "advisor@example.test";
  const pdf = {id:"pdf",name:"Results.pdf",contentBytes:PDF_BYTES,isPdf:true};
  const harness = createHarness({sharedAdvisorSenders:advisor,messages:[
    createMessage({sender:advisor,subject:"Quarterly materials",body:"Please see attached.",hasAttachments:true,attachments:[pdf],pdfAttachments:[pdf]})
  ]});
  const result=await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(result.proposalsCreated,1);
  assert.match(harness.analyzeCalls[0].source.sourceText,/Healing Innovations Total Units Sold/);
  assert.equal(harness.uploads.length,0);
});

test("cannot configure an advisor as both shared and holding-restricted", () => {
  assert.throws(()=>createHarness({
    sharedAdvisorSenders:"advisor@example.test",
    senderInvestmentScopes:'{"advisor@example.test":["healing-id"]}'
  }),/cannot also have a restricted holding list/);
});

test("an explicitly selected forward cannot bypass sender scope", async () => {
  const sender = "operator@example.test";
  const subject = "Fwd: Healing Innovations quarterly update";
  const message = createMessage({sender,subject,bodyContentType:"text",body:[
    "Please review", "", "Begin forwarded message:", "From: Reports <reports@example.test>",
    "Date: Wed, 2 Dec 2026 11:00:00 -0600", "Subject: Healing Innovations quarterly update", "",
    "Healing Innovations quarterly investor update: Total Units Sold: 57 (+5). The commercial team continues to track the pipeline and runway."
  ].join("\n")});
  const candidate = {graphMessageId:message.id,internetMessageId:message.internetMessageId,sender,
    receivedDateTime:message.receivedDateTime,eligibilityStatus:"not-yet-ingested"};
  for (const id of ["other-id","healing-id"]) {
    const harness=createHarness({exactMessage:message,allowedSenders:sender,
      senderInvestmentScopes:JSON.stringify({[sender]:[id]})});
    const result=await harness.service.recoverHistoricalSource({
      user:{email:"master@example.test",role:"master-editor"},candidate,now:new Date("2026-09-02T12:00:00Z")
    });
    assert.equal(result.proposalsCreated,id==="healing-id"?1:0);
    assert.equal(harness.analyzeCalls.length,id==="healing-id"?1:0);
    assert.equal(harness.uploads.length,0);
  }
});

test("an advisor’s quoted HTML or preview text cannot select the holding", async () => {
  const sender="advisor@example.test";
  const harness=createHarness({sharedAdvisorSenders:sender,messages:[
    createMessage({sender,subject:"Re: Healing Innovations",
      body:"<p>Checking back.</p><blockquote>Healing Innovations Total Units Sold: 57 (+5).</blockquote>"}),
    createMessage({sender,id:"preview",internetMessageId:"<preview@example.test>",subject:"Re: Healing Innovations",
      body:"",bodyPreview:"Healing Innovations quarterly update."})
  ]});
  const result=await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(result.skipped,2);
  assert.equal(harness.analyzeCalls.length,0);
  assert.equal(harness.savedProposals.length,0);
});

test("direct restricted intake stages same-issuer updates only for source-identified entities", async () => {
  const sender="operator@example.test";
  const rows=[
    {id:"water-bv",company:"Example Water",entity:"Beaman Ventures"},
    {id:"water-lee",company:"Example Water",entity:"Lee Beaman"}
  ];
  const report="Example Water sold 57 units this quarter and improved its operating pipeline.";
  const cases=[
    ["bv",report+"\nInvestor entity: Beaman Ventures"],
    ["lee",report+"\nInvestor: Lee Beaman"],
    ["unlabeled",report+" This is for Lee Beaman."],
    ["quoted",report+"\nOn Monday, the issuer wrote:\nInvestor: Lee Beaman"],
    ["conflicting",report+"\nInvestor: Lee Beaman\nLimited Partner: Beaman Ventures"]
  ];
  const messages=cases.map(([id,body])=>createMessage({id,internetMessageId:"<"+id+"@example.test>",sender,
    body,bodyContentType:"text",subject:"Example Water quarterly update"}));
  const harness=createHarness({messages,investments:rows,allowedSenders:sender,
    senderInvestmentScopes:JSON.stringify({[sender]:rows.map(row=>row.id)}),
    analysisFactory:({investments})=>({
      investmentMatch:{investmentId:investments[0].id,confidence:96},
      deterministicEvidence:{investmentId:investments[0].id,types:["sourceBody"]},
      materialDevelopments:[{summary:"Total units sold: 57.",evidenceStatus:"verified"}]
    })
  });
  const result=await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(result.proposalsCreated,2);
  assert.equal(result.skipped,3);
  assert.deepEqual(harness.savedProposals.map(proposal=>proposal.investmentId),["water-bv","water-lee"]);
  assert.ok(harness.savedProposals.every(proposal=>proposal.status==="pending"));
  assert.equal(harness.analyzeCalls.length,2);
  assert.equal(harness.uploads.length,0);
});

test("a directly attached report must itself name the issuer and investor if it supplies entity evidence", async()=>{
  const sender="operator@example.test";
  const rows=[
    {id:"water-bv",company:"Example Water",entity:"Beaman Ventures"},
    {id:"water-lee",company:"Example Water",entity:"Lee Beaman"}
  ];
  const pdfMessage=(id,name)=>{const pdf={id,name,contentBytes:PDF_BYTES,isPdf:true};return createMessage({
    id,internetMessageId:"<"+id+"@example.test>",sender,subject:"Example Water results",body:"Please see attached.",
    hasAttachments:true,attachments:[pdf],pdfAttachments:[pdf]
  });};
  const report="Example Water sold 57 units this quarter; investor operating update.\nInvestor entity: Lee Beaman";
  const harness=createHarness({
    messages:[pdfMessage("good-report","Results.pdf"),pdfMessage("no-issuer","Other.pdf")],
    investments:rows,allowedSenders:sender,senderInvestmentScopes:JSON.stringify({[sender]:rows.map(row=>row.id)}),
    extractPdfTextFromUpload:async({filename,fileData})=>({
      filename,buffer:Buffer.from(fileData,"base64"),pageCount:1,pages:[],
      combinedText:filename==="Results.pdf" ? report : "Quarterly operating update.\nInvestor entity: Lee Beaman",
      diagnostics:{extractionMethod:"mock"}
    }),
    analysisFactory:({investments})=>({
      investmentMatch:{investmentId:investments[0].id,confidence:96},
      deterministicEvidence:{investmentId:investments[0].id,types:["sourceBody"]},
      materialDevelopments:[{summary:"Total units sold: 57.",evidenceStatus:"verified"}]
    })
  });
  const result=await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(result.proposalsCreated,1);
  assert.equal(result.skipped,1);
  assert.equal(harness.savedProposals[0].investmentId,"water-lee");
  assert.equal(harness.savedProposals[0].status,"pending");
  assert.equal(harness.analyzeCalls.length,1);
  assert.equal(harness.uploads.length,0);
});

test("same-issuer routing rechecks the entity and exact holding before saving a pending proposal", async()=>{
  const sender="operator@example.test";
  const rows=[
    {id:"water-bv",company:"Example Water",entity:"Beaman Ventures"},
    {id:"water-lee",company:"Example Water",entity:"Lee Beaman"}
  ];
  const harness=createHarness({
    messages:[createMessage({sender,subject:"Example Water operating report",bodyContentType:"text",
      body:"Example Water sold 57 units this quarter.\nInvestor: Lee Beaman"})],
    investments:rows,allowedSenders:sender,senderInvestmentScopes:JSON.stringify({[sender]:rows.map(row=>row.id)}),
    analysisFactory:({investments})=>{
      rows[1]={...rows[1],entity:"Another Entity"};
      return {
        investmentMatch:{investmentId:investments[0].id,confidence:96},
        deterministicEvidence:{investmentId:investments[0].id,types:["sourceBody"]},
        materialDevelopments:[{summary:"Total units sold: 57.",evidenceStatus:"verified"}]
      };
    }
  });
  const result=await harness.service.checkForNewEmails({user:{email:"editor@example.test"}});
  assert.equal(harness.analyzeCalls.length,1);
  assert.equal(result.proposalsCreated,0);
  assert.equal(harness.savedProposals.length,0);
  assert.equal(harness.uploads.length,0);
});
