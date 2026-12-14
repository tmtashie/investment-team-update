const assert = require("node:assert/strict");
const { once } = require("node:events");
const { mkdtempSync, readFileSync, rmSync, writeFileSync } = require("node:fs");
const { tmpdir } = require("node:os");
const path = require("node:path");
const { test } = require("node:test");
const december8Email = require("./fixtures/summit-december-8-staging.json");
const { formatReportDateTime, formatReportMetadata } = require("../public/aiUpdateSafety");

const ENTITY = {
  ventures: "Beaman Ventures",
  personal: "Lee Beaman",
  ira: "Lee Beaman IRA",
  trust: "Katherine Trust"
};
const EDITOR = "editor@example.test";
const MASTER = "reviewer@example.test";
const VIEWER = "viewer@example.test";
const SENDER = "finance@synthetic.example";

function message(id, company, evidence, hasAttachments = false) {
  return {
    id,
    company,
    evidence,
    internetMessageId: `<${id}@example.test>`,
    conversationId: `thread-${id}`,
    subject: `${company} investor email`,
    from: { emailAddress: { address: SENDER, name: "Synthetic Sender" } },
    receivedDateTime: "2026-11-30T10:00:00Z",
    hasAttachments,
    body: { contentType: "html", content: `<p>${evidence}</p>` }
  };
}

const known = message("known", "Juniper Sensorworks",
  "Juniper Sensorworks official value is $2,400,000. Juniper Sensorworks started a synthetic warehouse pilot.", true);
const ambiguous = message("ambiguous", "Harbor Circuit",
  "Harbor Circuit is providing a quarterly operating update covering its synthetic pilot program.");
const failed = message("failed", "Copper Finch",
  "Copper Finch is inviting investors to review its seed round for a synthetic equipment business.", true);
const opportunity = message("opportunity", "Orchard Relay",
  "Orchard Relay is opening a seed round. Orchard Relay asks Beaman Ventures for a $250,000 check for this synthetic opportunity.");
const trust = message("trust", "Maple Wave",
  "Maple Wave started a synthetic warehouse pilot.");
const privateUpdate = message("private", "Cedar Signal",
  "Cedar Signal started a synthetic warehouse pilot.");

const summitFacts = [
  ["investedCapital", "$100,000", "BV has invested $100,000 in the position."],
  ["officialValue", "$125,000", "The official valuation on record is $125,000."],
  ["estimatedValuation", "$150,000", "Management estimates your investment is now worth $150,000."],
  ["revenue", "$600,000", "Revenue increased from $500,000 to $600,000."],
  ["MRR", "$240,000", "MRR increased from $200,000 to $240,000."],
  ["cashBalance", "$2.4 million", "Cash balance is $2.4 million."],
  ["monthlyBurn", "$150,000", "Monthly burn is $150,000."],
  ["newEnterpriseCustomers", "three", "We signed three new enterprise customers."]
];
const summit = {
  ...message("summit", "SUT", ["SUT investor update.", ...summitFacts.map((fact) => fact[2])].join(" "), true),
  receivedDateTime: "2026-12-01T01:10:00Z",
  sentDateTime: "2026-12-01T00:05:00Z",
  webLink: "https://outlook.office.com/mail/inbox/id/synthetic-summit"
};
const summitFollowUp = {
  ...message("summit-followup", "SUT", "SUT investor update. Revenue was $660,000. MRR reached $264,000."),
  receivedDateTime: "2026-12-03T03:10:00Z"
};

const portfolio = [
  { id: "bv", company: known.company, entity: ENTITY.ventures, officialValue: "2000000",
    reportUpdates: [{ date: "2026-10-01", summary: "Prior synthetic valuation was $2,000,000." }] },
  { id: "shared-bv", company: ambiguous.company, entity: ENTITY.ventures, officialValue: "3000000" },
  { id: "shared-personal", company: ambiguous.company, entity: ENTITY.personal, officialValue: "4000000",
    assetType: "Public Stock" },
  { id: "trust", company: trust.company, entity: ENTITY.trust, officialValue: "5000000" },
  { id: "ira", company: privateUpdate.company, entity: ENTITY.ira, officialValue: "6000000" },
  { id: "summit", company: "Summit Technologies, Inc.", createdAt: "2026-09-01T12:00:00Z",
    entity: ENTITY.ventures, amount: "100000", officialValue: "125000", internalValue: "120000", currency: "USD" },
  { id: "summit-earlier", company: "Summit Technologies, Inc.", createdAt: "2026-08-01T12:00:00Z",
    entity: ENTITY.ventures, officialValue: "", investmentAliases: ["SUT", "Summit Tech"] }
];

const attachmentBytes = Buffer.from("Synthetic board evidence, stored byte for byte.\n");
function attachment(source) {
  return {
    id: `file-${source.id}`,
    name: source.id === "known" ? "board-notes.txt" : "missing-deck.txt",
    contentType: "text/plain",
    size: attachmentBytes.length
  };
}

test("Microsoft 365 acceptance trial through the authenticated HTTP app", async (t) => {
  const dir = mkdtempSync(path.join(tmpdir(), "m365-intake-acceptance-"));
  const holdingsFile = path.join(dir, "investments.json");
  writeFileSync(holdingsFile, JSON.stringify(portfolio));

  const environment = {
    DATA_DIR: dir,
    NODE_ENV: "test",
    TEAM_USERS: `${MASTER}:synthetic:master-editor,${EDITOR}:synthetic:editor,${VIEWER}:synthetic:dashboard-viewer`,
    SESSION_SECRET: "synthetic-acceptance-session",
    AI_EMAIL_INTAKE_ENABLED: "true",
    AI_EMAIL_AUTO_MONITOR_ENABLED: "false",
    AI_EMAIL_SCHEDULER_TOKEN: "synthetic-scheduler-token-00000000000",
    AI_EMAIL_ALLOWED_SENDERS: SENDER,
    AI_EMAIL_ALLOWED_DOMAINS: "",
    MICROSOFT_TENANT_ID: "synthetic-tenant",
    MICROSOFT_CLIENT_ID: "synthetic-client",
    MICROSOFT_CLIENT_SECRET: "synthetic-credentials",
    MICROSOFT_MAILBOX_USER: "intake@example.test",
    MICROSOFT_MAIL_FOLDER_NAME: "Synthetic Intake",
    AI_EMAIL_MAX_MESSAGES_PER_RUN: "10",
    OPENAI_API_KEY: "synthetic-model-token"
  };
  const previous = Object.fromEntries(Object.keys(environment).map((key) => [key, process.env[key]]));
  Object.assign(process.env, environment);

  const realFetch = global.fetch;
  let source = known;
  let recovered = false;
  let modelCalls = 0;
  let manualModelOutput;
  let priorContextPresent = false;
  let failedDownloads = 0;
  const unexpectedRequests = [];
  const graphMailbox = "/v1.0/users/intake%40example.test";
  const recoveredEvidence = Buffer.from("Synthetic recovered memo needs manual review.\n");

  global.fetch = async (input, options) => {
    const url = new URL(input);
    if (url.href === "https://login.microsoftonline.com/synthetic-tenant/oauth2/v2.0/token" &&
        options.method === "POST") {
      return Response.json({ access_token: "synthetic-graph-token" });
    }
    if (url.origin === "https://graph.microsoft.com" && options.method === "GET" &&
        options.headers.Authorization === "Bearer synthetic-graph-token") {
      const route = url.pathname.slice(graphMailbox.length);
      if (url.pathname.startsWith(graphMailbox + "/")) {
        if (route === "/mailFolders") {
          return Response.json({ value: [{ id: "synthetic-folder", displayName: "Synthetic Intake" }] });
        }
        if (route === "/mailFolders/synthetic-folder/messages") return Response.json({ value: [source] });
        if (route === `/messages/${source.id}`) {
          return Response.json({ ...source, parentFolderId: "synthetic-folder" });
        }
        if (route === `/messages/${source.id}/attachments`) {
          return Response.json({ value: [attachment(source)] });
        }
        if (route === `/messages/${source.id}/attachments/${attachment(source).id}`) {
          if (source === failed && !recovered) {
            failedDownloads++;
            return Response.json({ error: { message: "Synthetic attachment download failed." } }, { status: 503 });
          }
          const bytes = source === failed ? recoveredEvidence : attachmentBytes;
          return Response.json({ ...attachment(source), size: bytes.length, contentBytes: bytes.toString("base64") });
        }
      }
    }
    if (url.href === "https://api.openai.com/v1/responses" && options.method === "POST") {
      modelCalls++;
      const prompt = JSON.parse(options.body).input[1].content[0].text;
      let response;
      if (manualModelOutput) {
        assert.match(prompt, /December revenue, compared with/);
        return Response.json({ output_text: JSON.stringify(manualModelOutput) });
      }
      if (prompt.startsWith("You are partitioning")) {
        const evidence = source === summit ? "SUT investor update." : source.evidence;
        response = { opportunities: [{ name: source.company, emailEvidence: [evidence], attachmentIds: [] }] };
      } else if (prompt.startsWith("You are analyzing untrusted")) {
        if (source.company === known.company) {
          priorContextPresent = prompt.includes("Prior synthetic valuation was $2,000,000.");
        }
        if (source === summit || source === summitFollowUp) {
          const facts = source === summit ? summitFacts : [
            ["revenue", "$660,000", "Revenue was $660,000."],
            ["MRR", "$264,000", "MRR reached $264,000."]
          ];
          if (source === summitFollowUp && prompt.includes("Revenue increased from $500,000 to $600,000.")) {
            priorContextPresent = true;
          }
          response = {
            extractedFacts: facts.map(([field, value, sourceEvidence]) => ({ field, value, sourceEvidence, confidence: 98 }))
          };
          return Response.json({ output_text: JSON.stringify(response) });
        }
        const sentence = source.evidence.split(". ").at(-1);
        const financialEvidence = "Juniper Sensorworks official value is $2,400,000.";
        const financialClaim = { field: "officialValue", sourceEvidence: financialEvidence, confidence: 98 };
        response = {
          extractedFacts: source.company === known.company ? [{ ...financialClaim, value: "$2,400,000" }] : [],
          proposedChanges: source.company === known.company ? [{ ...financialClaim, proposedValue: "$2,400,000" }] : [],
          materialDevelopments: [{ category: "Operations", summary: sentence, sourceEvidence: sentence, confidence: 98 }]
        };
      } else if (prompt.includes("Schema keys: isPotentialNewDeal")) {
        response = {
          isPotentialNewDeal: source === failed || source === opportunity || source === privateUpdate,
          companyName: { value: source.company, sourceEvidence: source.evidence },
          dealSummary: { value: source.evidence, sourceEvidence: source.evidence },
          proposedCheckSize: source === opportunity
            ? { value: "$250,000", sourceEvidence: "Orchard Relay asks Beaman Ventures for a $250,000 check for this synthetic opportunity." }
            : ""
        };
      } else {
        assert.fail("Unexpected model prompt");
      }
      return Response.json({ output_text: JSON.stringify(response) });
    }
    unexpectedRequests.push(`${options.method} ${url.origin}${url.pathname}`);
    throw new Error("Trial blocked an unexpected outbound request.");
  };

  let server;
  t.after(async () => {
    global.fetch = realFetch;
    for (const [key, value] of Object.entries(previous)) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
    if (server?.listening) await new Promise((resolve) => server.close(resolve));
    rmSync(dir, { recursive: true, force: true });
    assert.deepEqual(unexpectedRequests, []);
  });
  ({ server } = require("../server"));
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  const base = `http://127.0.0.1:${server.address().port}`;
  async function request(route, { status = 200, method = "GET", cookie, body, headers, binary } = {}) {
    const response = await realFetch(base + route, {
      method,
      headers: { ...(cookie ? { Cookie: cookie } : {}), ...(body ? { "Content-Type": "application/json" } : {}), ...headers },
      body: body ? JSON.stringify(body) : undefined
    });
    const value = binary ? Buffer.from(await response.arrayBuffer()) : await response.json();
    assert.equal(response.status, status, `${method} ${route}: ${JSON.stringify(value)}`);
    return { value, response };
  }
  async function login(email) {
    const { response } = await request("/api/session", { method: "POST", body: { email, password: "synthetic" } });
    return response.headers.get("set-cookie").split(";")[0];
  }
  const master = await login(MASTER);
  const editor = await login(EDITOR);
  const viewer = await login(VIEWER);
  const baseline = readFileSync(holdingsFile, "utf8");
  const intake = "/api/ai-email-intake/check";
  const proposalPath = "/api/ai-update-proposals";
  const confirmUnchanged = () => assert.equal(readFileSync(holdingsFile, "utf8"), baseline);
  async function runIntake(cookie) {
    const { value: started } = await request(intake, { method: "POST", cookie, status: 202 });
    assert.equal(started.run.status, "running");
    const id = started.run.id;
    for (let attempt = 0; attempt < 200; attempt++) {
      const { value } = await request(intake, { cookie });
      assert.equal(value.run.id, id);
      if (value.run.status !== "running") {
        assert.equal(value.run.status, "completed", JSON.stringify(value));
        assert.ok(value.run.result, JSON.stringify(value));
        return value.run.result;
      }
      await new Promise(resolve => setTimeout(resolve, 5));
    }
    assert.fail("Manual intake did not complete");
  }
  await request(intake, { status: 401 });
  await request(intake, { cookie: viewer, status: 403 });
  async function check(messageToCheck, cookie = master) {
    source = messageToCheck;
    const value = await runIntake(cookie);
    assert.equal(value.checked, 1, JSON.stringify(value));
    confirmUnchanged();
    return value;
  }
  async function readProposal(id, cookie = master) {
    const { value } = await request(`${proposalPath}/${id}`, { cookie });
    return value.proposal;
  }
  async function pending(messageToCheck, cookie) {
    const result = await check(messageToCheck, cookie);
    assert.equal(result.proposalsCreated, 1, JSON.stringify(result));
    const proposal = await readProposal(result.results[0].proposalIds[0]);
    assert.equal(proposal.status, "pending");
    assert.equal(proposal.sender, SENDER);
    assert.equal(proposal.subject, messageToCheck.subject);
    assert.equal(proposal.sourceDate, messageToCheck.receivedDateTime);
    return proposal;
  }

  let knownProposal;
  let newDeal;
  await t.test("existing update preserves verified evidence, compares prior data and saves attachment bytes", async () => {
    knownProposal = await pending(known);
    assert.equal(knownProposal.investmentId, "bv");
    assert.equal(knownProposal.entityId, ENTITY.ventures);
    assert.equal(knownProposal.extractedData.source.graphMessageId, known.id);
    assert.equal(knownProposal.extractedData.source.internetMessageId, known.internetMessageId);
    assert.equal(knownProposal.extractedData.materialDevelopments[0].evidenceStatus, "verified");
    assert.match(knownProposal.extractedData.materialDevelopments[0].sourceEvidence, /warehouse pilot/);
    assert.equal(priorContextPresent, true);
    const comparison = knownProposal.proposedChanges.find((change) => change.field === "officialValue");
    assert.ok(comparison, JSON.stringify(knownProposal));
    assert.match(comparison.currentValue, /2,?000,?000/);
    assert.match(comparison.proposedValue, /2,?400,?000/);
    assert.deepEqual((await request(knownProposal.documents[0].url, { cookie: master, binary: true })).value, attachmentBytes);
  });

  await t.test("ambiguous holdings across venture and personal entities require manual resolution", async () => {
    const proposal = await pending(ambiguous);
    assert.equal(proposal.proposalType, "new-deal");
    assert.equal(proposal.investmentId, "");
    assert.equal(proposal.matchResult.status, "ambiguous");
    assert.deepEqual(new Set(proposal.matchResult.candidates.map((candidate) => candidate.entityName)),
      new Set([ENTITY.ventures, ENTITY.personal]));
    await request(`${proposalPath}/${proposal.id}/approve-new-deal`, { method: "POST", cookie: master, status: 409 });
    await request(`${proposalPath}/${proposal.id}`, { cookie: editor, status: 404 });
    confirmUnchanged();
  });

  await t.test("duplicate delivery with a changed Graph ID creates no second proposal or model call", async () => {
    const calls = modelCalls;
    const result = await check({ ...known, id: "known-redelivery" });
    assert.equal(result.proposalsCreated, 0);
    assert.equal(result.skipped, 1);
    assert.deepEqual(result.results[0].proposalIds, [knownProposal.id]);
    assert.equal(modelCalls, calls);
  });

  await t.test("failed attachment remains visible as unresolved while body evidence is reviewable", async () => {
    const proposal = await pending(failed);
    assert.equal(failedDownloads, 1);
    assert.equal(proposal.dealData.dealSummary.evidenceStatus, "verified");
    const document = proposal.documents.find((entry) => entry.name === "missing-deck.txt");
    assert.ok(document, JSON.stringify(proposal.documents));
    assert.equal(document.preservationStatus, "unresolved");
    assert.match(document.reason, /download failed/i);
    assert.equal(document.url, "");
    recovered = true;
    const { value } = await request("/api/ai-email-intake/reanalyze", {
      method: "POST", cookie: master, body: { proposalId: proposal.id }
    });
    assert.deepEqual(value.refreshedProposalIds, [proposal.id]);
    const [recoveredDocument] = (await readProposal(proposal.id)).documents;
    assert.equal(recoveredDocument.preservationStatus, "preserved");
    assert.deepEqual((await request(recoveredDocument.url, { cookie: master, binary: true })).value, recoveredEvidence);
    confirmUnchanged();
  });

  await t.test("a new opportunity remains pending and its proposed amount requires human confirmation", async () => {
    newDeal = await pending(opportunity);
    assert.equal(newDeal.proposalType, "new-deal");
    assert.equal(newDeal.matchResult.status, "no-match");
    assert.equal(newDeal.amountConfirmed, false);
    assert.equal(newDeal.entityConfirmed, false);
    assert.equal(newDeal.dealData.proposedCheckSize.evidenceStatus, "verified");
    await request(`${proposalPath}/${newDeal.id}/approve-new-deal`, { method: "POST", cookie: master, status: 409 });
    await request(`${proposalPath}/${newDeal.id}/approve-new-deal`, { method: "POST", cookie: editor, status: 403 });
    confirmUnchanged();
  });

  await t.test("intake cannot select a visible holding by excluding a hidden competitor", async () => {
    const result = await check({ ...ambiguous, id: "separate-ambiguous", internetMessageId: "<separate@example.test>" }, editor);
    assert.equal(result.proposalsCreated, 0);
    assert.doesNotMatch(JSON.stringify(result), /shared-personal/);
    const restrictedResult = await check(privateUpdate, editor);
    assert.equal(restrictedResult.proposalsCreated, 0);
    const privateProposal = await pending(privateUpdate);
    assert.equal(privateProposal.entityId, ENTITY.ira);
    await request(`${proposalPath}/${privateProposal.id}`, { cookie: editor, status: 404 });
    const duplicate = await check(privateUpdate, editor);
    assert.equal(duplicate.skipped, 1);
    assert.deepEqual(duplicate.results[0].proposalIds, []);
    const trustProposal = await pending(trust);
    assert.equal(trustProposal.investmentId, "trust");
    assert.equal(trustProposal.entityId, ENTITY.trust);
  });

  await t.test("only authenticated human review can append a report or create a synthetic pipeline lead", async () => {
    const approval = `${proposalPath}/${knownProposal.id}/approve`;
    await request(approval, { method: "POST", status: 401 });
    await request(approval, { method: "POST", cookie: viewer, status: 403 });
    await request("/api/ai-email-intake/scheduled-check", {
      method: "POST", status: 503, headers: { Authorization: `Bearer ${environment.AI_EMAIL_SCHEDULER_TOKEN}` }
    });
    confirmUnchanged();

    const { value: approved } = await request(approval, { method: "POST", cookie: master });
    assert.equal(approved.proposal.reviewedBy, MASTER);
    assert.equal(approved.applyResult.applied, true);
    const updated = JSON.parse(readFileSync(holdingsFile, "utf8"));
    assert.match(updated.find((row) => row.id === "bv").reportUpdates[0].summary, /warehouse pilot/);
    assert.equal(updated.find((row) => row.id === "bv").officialValue, portfolio[0].officialValue);
    // Compare stored records for unrelated holdings after normal application reads.
    for (const record of portfolio.slice(1)) {
      const actual = updated.find((row) => row.id === record.id);
      assert.equal(actual.officialValue, record.officialValue);
      assert.equal(actual.entity, record.entity);
    }

    await request(`${proposalPath}/${newDeal.id}`, {
      method: "PATCH", cookie: master, body: { entityConfirmed: true, proposedEntity: ENTITY.trust }
    });
    const { value: approvedDeal } = await request(`${proposalPath}/${newDeal.id}/approve-new-deal`, {
      method: "POST", cookie: master
    });
    assert.equal(approvedDeal.proposal.reviewedBy, MASTER);
    assert.equal(approvedDeal.investment.entity, ENTITY.trust);
    assert.equal(approvedDeal.investment.status, "New Lead");
    assert.equal(approvedDeal.investment.amount, "");
    await request(`${proposalPath}/${newDeal.id}/approve-new-deal`, { method: "POST", cookie: master });
    const final = JSON.parse(readFileSync(holdingsFile, "utf8"));
    assert.equal(final.length, portfolio.length + 1);
    assert.equal(final.filter((row) => row.sourceProposalId === newDeal.id).length, 1);
  });
  await t.test("Summit financial evidence survives approval, reload and a subsequent investor update", async () => {
    const holdingsBefore = readFileSync(holdingsFile, "utf8");
    source = summit;
    async function submitSummit() {
      const intakeResult = await runIntake(master);
      assert.equal(intakeResult.proposalsCreated, 1, JSON.stringify(intakeResult));
      const proposal = await readProposal(intakeResult.results[0].proposalIds[0]);
      assert.equal(proposal.investmentId, "summit");
      assert.equal(proposal.status, "pending");
      return proposal;
    }
    const proposal = await submitSummit();
    assert.equal(readFileSync(holdingsFile, "utf8"), holdingsBefore);
    assert.equal(proposal.sourceDate, summit.receivedDateTime);
    assert.ok(proposal.extractedData.facts.filter((fact) => fact.evidenceStatus === "verified").length >= summitFacts.length);
    const approval = `${proposalPath}/${proposal.id}/approve`;
    const { value: approved } = await request(approval, { method: "POST", cookie: master });
    assert.equal(approved.applyResult.applied, true);
    async function getCompany() {
      const { value } = await request("/api/investments", { cookie: editor });
      return value.companies.find((company) => company.company === "Summit Technologies, Inc.");
    }
    const company = await getCompany();
    const report = company.reportUpdates[0];
    assert.equal(report.date, "2026-11-30");
    assert.equal(report.aiSourceDate, summit.receivedDateTime);
    assert.equal(report.aiSourceSentAt, summit.sentDateTime);
    assert.equal(report.reportPeriod, "");
    assert.equal(report.aiSourceUrl, summit.webLink);
    assert.match(report.aiSourceText, /three new enterprise customers/);
    assert.deepEqual((await request(report.aiSourceMaterials[0].url, { cookie: editor, binary: true })).value, attachmentBytes);
    assert.equal(report.expectedMoic, 1.5);
    assert.match(report.expectedMoicBasis, /estimated stake value/);
    const metrics = Object.fromEntries(report.aiMetrics.filter((metric) => metric.role !== "prior").map((metric) => [metric.key, metric]));
    for (const [key, value] of Object.entries({
      invested: "$100,000", officialValue: "$125,000", estimatedValuation: "$150,000",
      revenue: "$600,000", mrr: "$240,000", cash: "$2.4 million", monthlyBurn: "$150,000",
      newCustomers: "3", calculatedRunway: "16"
    })) {
      assert.equal(metrics[key]?.value, value, JSON.stringify(report.aiMetrics));
      assert.ok(metrics[key].sourceEvidence);
    }
    assert.equal(metrics.revenue.previousValue, "$500,000");
    assert.equal(metrics.mrr.previousValue, "$200,000");
    assert.equal(metrics.revenue.changePercent, 20);
    assert.equal(metrics.mrr.changePercent, 20);
    assert.match(metrics.calculatedRunway.sourceEvidence, /\$2\.4 million[\s\S]*\$150,000/);
    assert.equal(company.updates[0].amount, "100000");
    assert.equal(company.updates[0].officialValue, "125000");
    assert.equal(company.updates[0].internalValue, "120000");

    source = summitFollowUp;
    priorContextPresent = false;
    const followUp = await submitSummit();
    assert.equal(priorContextPresent, true);
    await request(`${proposalPath}/${followUp.id}/approve`, { method: "POST", cookie: master });
    const [latest, older] = (await getCompany()).reportUpdates;
    assert.equal(older.aiProposalId, proposal.id);
    assert.equal(latest.date, "2026-12-02");
    for (const [key, previousValue] of [["revenue", "$600,000"], ["mrr", "$240,000"]]) {
      const metric = latest.aiMetrics.find((item) => item.key === key);
      assert.equal(metric.previousValue, previousValue);
      assert.equal(metric.changePercent, 10);
      assert.equal(metric.previousReportDate, "2026-11-30");
      assert.match(metric.previousEvidence, /increased from/);
    }
  });

  await t.test("December 8 live staging email through the manual analysis, staging and approval routes", async () => {
    const [revenue, mrr, operating, customers, estimate] = december8Email.sourceText.split("\n");
    const holdings = JSON.parse(readFileSync(holdingsFile, "utf8"));
    // The staging name has no configured trading-name alias and no competing Summit holding.
    const summitRows = holdings.filter((row) => /Summit Technologies/.test(row.company));
    const otherHoldings = holdings.filter((row) => !summitRows.includes(row));
    const stagingHolding = {
      id: "summit-dec8", company: "STAGING TEST- Summit Technologies", entity: ENTITY.ventures,
      investmentAliases: [], amount: "100000", officialValue: "125000", internalValue: "125000",
      currency: "USD", capitalActivity: [{ type: "Capital Contribution", amount: "100000", date: "2026-01-15" }]
    };
    writeFileSync(holdingsFile, JSON.stringify([...otherHoldings, stagingHolding]));
    const baseline = readFileSync(holdingsFile, "utf8");
    const sourceFact = (field, value, sourceEvidence, extra = {}) => ({ field, value, sourceEvidence, ...extra });
    const financialFacts = [
      sourceFact("Revenue", 660000, revenue, { unit: "USD" }),
      sourceFact("monthly recurring revenue", "$264,000", mrr),
      sourceFact("cashBalance", "$2.25 million", operating),
      sourceFact("net burn", "$125,000", operating),
      sourceFact("additional enterprise customers", "two", customers)
    ];
    const modelOutputs = [
      {
        investmentMatch: { investmentId: "summit-dec8", confidence: 98 },
        extractedFacts: financialFacts,
        proposedChanges: [{ field: "Revenue", currentValue: "Not currently recorded", proposedValue: 660000, sourceEvidence: revenue }],
        materialDevelopments: [{ category: "Customer", summary: customers, sourceEvidence: customers }]
      },
      {
        investmentMatch: { investmentId: "", confidence: 15 },
        extracted_facts: [
          ...financialFacts.slice(0, -1),
          sourceFact("officialValue", 165000, estimate, { unit: "USD", period: "December 2026" }),
          sourceFact("expectedMoic", "1.75x", estimate)
        ],
        proposed_changes: [{ field: "revenue", current_value: "$500,000", proposed_value: "$660,000", source_evidence: "Summit Technologies generated $660,000 in December revenue" }],
        materialDevelopments: [{ category: "Customer", summary: customers, sourceEvidence: customers }]
      },
      {
        investmentMatch: { investmentId: "summit-dec8", confidence: 70 },
        extractedFacts: [...financialFacts, sourceFact("ownership stake value", "$165k", estimate)],
        proposedChanges: [],
        materialDevelopments: [{ category: "Valuation", summary: "Beaman Ventures' ownership stake is worth $165,000.", sourceEvidence: estimate }]
      }
    ];
    let preview;
    for (const modelOutput of modelOutputs) {
      manualModelOutput = modelOutput;
      const { value } = await request(proposalPath + "/analyze", { method: "POST", cookie: master, body: december8Email });
      const { analysis } = value;
      assert.equal(analysis.investmentMatch.investmentId, stagingHolding.id);
      assert.equal(analysis.investmentMatch.confidence, 96);
      assert.deepEqual(analysis.deterministicEvidence.types, ["sourceBody"]);
      assert.doesNotMatch(analysis.warnings.join(" "), /lacks explicit|confidence was capped|plausible investment matches/);
      assert.equal(analysis.entityMatch.entityName, ENTITY.ventures);
      assert.equal(analysis.expectedMoic, 1.65);
      const comparison = analysis.reportMetrics.find((metric) => metric.key === "revenue" && metric.role === "reported");
      assert.equal(comparison.previousValue, "$600,000");
      assert.equal(comparison.changePercent, 10);
      assert.match(comparison.previousEvidence, /compared with \$600,000/);
      assert.ok(analysis.reportMetrics.some((metric) => metric.key === "estimatedValuation" && /\$165,000/.test(metric.sourceEvidence)));
      assert.ok(analysis.reportMetrics.every((metric) => metric.key !== "officialValue"));
      assert.ok(analysis.proposedChanges.every((change) => change.currentValue === "$600,000"));
      if (!preview) preview = value;
    }
    manualModelOutput = undefined;
    const { analysis, source: original } = preview;
    const { value: staged } = await request(proposalPath, {
      method: "POST", cookie: master, status: 201,
      body: {
        investmentId: analysis.investmentMatch.investmentId,
        entityId: analysis.entityMatch.entityId,
        sourceType: original.sourceType, sender: original.sender, subject: original.subject,
        sourceDate: original.sourceDate, sourceIdentifier: original.sourceIdentifier,
        extractedData: {
          facts: analysis.extractedFacts,
          materialDevelopments: analysis.materialDevelopments,
          source: { originalText: original.sourceText }
        },
        proposedChanges: analysis.proposedChanges
      }
    });
    assert.equal(staged.proposal.proposedChanges[0].currentValue, "$600,000");
    assert.equal(staged.proposal.status, "pending");
    assert.equal(readFileSync(holdingsFile, "utf8"), baseline);

    await request(`${proposalPath}/${staged.proposal.id}/approve`, { method: "POST", cookie: master });
    const { value } = await request("/api/investments", { cookie: editor });
    const company = value.companies.find((record) => record.company === stagingHolding.company);
    const [report] = company.reportUpdates;
    const metrics = Object.fromEntries(report.aiMetrics.filter((metric) => metric.role !== "prior").map((metric) => [metric.key, metric]));
    assert.equal(report.date, "2026-12-08");
    assert.equal(report.contactEmailed, december8Email.sender);
    assert.equal(report.subjectLine, december8Email.subject);
    assert.equal(report.aiSourceText, december8Email.sourceText);
    assert.match(report.originalNotes, /Approved at: [^\n]+(?:CST|CDT)/);
    assert.equal(formatReportDateTime("2026-12-08T21:26:34.854Z"), "Dec 8, 2026, 3:26 PM CST");
    assert.doesNotMatch(formatReportMetadata("Approved at: 2026-12-08T21:26:34.854Z"), /T21:26/);
    assert.equal(report.expectedMoic, 1.65);
    assert.equal(metrics.estimatedValuation.value, "$165,000");
    assert.equal(metrics.mrr.changePercent, 10);
    assert.equal(metrics.calculatedRunway.value, "18");
    assert.equal(metrics.newCustomers.value, "2");
    for (const match of [/Revenue: \$660,000.*\+10%/, /Monthly recurring revenue: \$264,000.*\+10%/, /Cash balance: \$2.25 million/, /Monthly cash burn: \$125,000/, /18 months/, /\$165,000/, /1.65×/, /two additional enterprise customers/]) {
      assert.match(report.aiSummary, match);
    }
    for (const field of ["amount", "officialValue", "internalValue"]) {
      assert.equal(company.updates[0][field], stagingHolding[field]);
    }
    assert.equal(Number(company.updates[0].officialValue) / Number(company.updates[0].amount), 1.25);
  });

});
