const test = require("node:test");
const assert = require("node:assert/strict");
const { generateInvestmentMatchCandidates } = require("../services/investmentMatchService");
const { hasAutomatedExplicitInvestmentMatch } = require("../services/aiEmailIntakeService");

test("shared matcher returns a confident deterministic existing investment", () => {
  const result = generateInvestmentMatchCandidates({
    source: { subject: "Acme Robotics seed round", sender: "founder@acmerobotics.com", sourceText: "Acme Robotics investor update" },
    investments: [{ id: "acme", company: "Acme Robotics", entity: "Beaman Ventures", investmentAliases: ["Acme"] }]
  });
  assert.equal(result.status, "existing-confident");
  assert.equal(result.best.investmentId, "acme");
  assert.deepEqual(result.best.evidenceTypes, ["sourceBody", "senderDomain"]);
});

test("competing deterministic candidates are ambiguous", () => {
  const result = generateInvestmentMatchCandidates({
    source: { subject: "Atlas update", sourceText: "Atlas Holdings and Atlas Health are referenced in this opportunity." },
    investments: [
      { id: "atlas-holdings", company: "Atlas Holdings", entity: "Beaman Ventures" },
      { id: "atlas-health", company: "Atlas Health", entity: "Beaman Ventures" }
    ]
  });
  assert.equal(result.status, "ambiguous");
  assert.equal(result.hasCompetingCandidate, true);
  assert.equal(result.candidates.length, 2);
});

test("Beaman Ventures house domain does not support Company Ventures by domain alone", () => {
  const result = generateInvestmentMatchCandidates({
    source: { subject: "Test CHRP", sender: "tyler@beamanventures.com", sourceText: "CHRP introduction and attached deck." },
    investments: [{ id: "company-ventures", company: "Company Ventures", entity: "Beaman Ventures" }],
    houseDomains: "beamanventures.com"
  });

  assert.equal(result.status, "no-match");
  assert.equal(result.candidates.length, 0);
});

test("legitimate company domain still supports Company Ventures", () => {
  const result = generateInvestmentMatchCandidates({
    source: { subject: "Investor update", sender: "founder@companyventures.com", sourceText: "Quarterly investor update." },
    investments: [{ id: "company-ventures", company: "Company Ventures", entity: "Beaman Ventures" }],
    houseDomains: "beamanventures.com"
  });

  assert.equal(result.status, "existing-possible");
  assert.equal(result.best.investmentId, "company-ventures");
  assert.equal(result.best.hasDomainEvidence, true);
});

test("explicit Company Ventures evidence still matches from a house-domain sender", () => {
  const result = generateInvestmentMatchCandidates({
    source: {
      subject: "Company Ventures quarterly update",
      sender: "tyler@subdomain.beamanventures.com",
      sourceText: "Company Ventures reported its quarterly operating results."
    },
    investments: [{ id: "company-ventures", company: "Company Ventures", entity: "Beaman Ventures" }],
    houseDomains: ["beamanventures.com"]
  });

  assert.equal(result.status, "existing-confident");
  assert.equal(result.best.hasExplicitNameEvidence, true);
  assert.equal(result.best.hasDomainEvidence, false);
});

test("house-domain-only false match cannot pass automated proposal eligibility", () => {
  const result = generateInvestmentMatchCandidates({
    source: { subject: "Test CHRP", sender: "tyler@beamanventures.com", sourceText: "CHRP introduction." },
    investments: [{ id: "company-ventures", company: "Company Ventures", entity: "Beaman Ventures" }],
    houseDomains: "beamanventures.com"
  });
  const analysis = {
    investmentMatch: result.best
      ? { investmentId: result.best.investmentId, reason: result.best.reason }
      : { investmentId: "", reason: "" },
    candidates: result.candidates
  };

  assert.equal(hasAutomatedExplicitInvestmentMatch(analysis), false);
});

test("compact aliases must occupy complete normalized source tokens", () => {
  const result = generateInvestmentMatchCandidates({
    source: { sourceText: "The integration uses a FINSYNChronization process." },
    investments: [{ id: "finsync", company: "FINSYNC", entity: "Beaman Ventures" }]
  });

  assert.equal(result.status, "no-match");
  assert.equal(result.candidates.length, 0);
});

test("compact aliases still match complete punctuation-normalized tokens", () => {
  const result = generateInvestmentMatchCandidates({
    source: { sourceText: "ELF Beauty issued its monthly investor update." },
    investments: [{ id: "elf", company: "E.L.F. Beauty", entity: "Beaman Ventures" }]
  });

  assert.equal(result.status, "existing-confident");
  assert.deepEqual(result.best.evidenceTypes, ["sourceBody"]);
});

test("sender domain substrings are not deterministic evidence", () => {
  const result = generateInvestmentMatchCandidates({
    source: { sender: "updates@sunbeam.com", sourceText: "Monthly investor report." },
    investments: [{ id: "beam", company: "Beam", entity: "Beaman Ventures" }]
  });

  assert.equal(result.status, "no-match");
  assert.equal(result.candidates.length, 0);
});


test("registered case-sensitive acronyms and later Unicode names match without weakening entity ambiguity", () => {
  const holdings = [{
    id: "summit", company: "Súmmit Technologies, Inc.", entity: "Beaman Ventures", investmentAliases: ["SUT", "Summit Tech"]
  }];
  const match = (sourceText, investments = holdings) => generateInvestmentMatchCandidates({ source: { sourceText }, investments });
  assert.equal(match("SUT investor report").best.investmentId, "summit");
  assert.equal(match("SUTter and sut are unrelated words").status, "no-match");
  assert.equal(match("Investor introduction ".repeat(80) + "Summit Technologies posted earnings.").best.investmentId, "summit");
  assert.equal(match("Summit Tech review", [...holdings, { ...holdings[0], id: "trust", entity: "Trust" }]).status, "ambiguous");
});

test("a staging record prefix does not require a configured alias, and duplicate holdings stay ambiguous", () => {
  const investments = [{
    id: "staging-summit", company: "STAGING TEST- Summit Technologies", entity: "Beaman Ventures", investmentAliases: []
  }];
  const source = { subject: "Summit Technologies - December 2026 Investor Update" };
  assert.equal(generateInvestmentMatchCandidates({ source, investments }).status, "existing-confident");
  assert.equal(generateInvestmentMatchCandidates({
    source: { subject: "STAGING TEST - investor update" }, investments
  }).status, "no-match");
  assert.equal(generateInvestmentMatchCandidates({
    source, investments: [...investments, { id: "trust", company: "Summit Technologies", entity: "Trust" }]
  }).status, "ambiguous");
});


test("financial text and a recipient company name cannot manufacture confident matches", () => {
  const source = {
    subject: "Summit Technologies investor update",
    sender: "team@example.test",
    sourceText: "Summit Technologies reported revenue of $660,000. Cash is $2.25 million. Management estimates an Example Ventures stake at $165,000."
  };
  const unrelated = [
    { id: "cash", company: "Cash", entity: "Example Ventures" },
    { id: "ventures", company: "Company Ventures", entity: "Example Ventures" }
  ];
  const absent = generateInvestmentMatchCandidates({ source, investments: unrelated });
  assert.equal(absent.status, "no-match");
  assert.deepEqual(absent.candidates, []);
  const investment = { id: "summit", company: "Summit Technologies, Inc.", entity: "Example Ventures" };
  const present = generateInvestmentMatchCandidates({ source, investments: [...unrelated, investment] });
  assert.equal(present.status, "existing-confident");
  assert.deepEqual(present.candidates.map((candidate) => candidate.investmentId), ["summit"]);
  assert.equal(generateInvestmentMatchCandidates({
    source, investments: [...unrelated, investment, { ...investment, id: "summit-trust", entity: "Example Trust" }]
  }).status, "ambiguous");
});

test("specific multiword investment names remain matchable but do not collapse to a generic word", () => {
  const holdings = [
    { id: "alpha", company: "Alpha Holdings" },
    { id: "beta", company: "Company Ventures" }
  ];
  assert.equal(generateInvestmentMatchCandidates({
    source: { sourceText: "Alpha Health is expanding. The recipient is Example Ventures." },
    investments: holdings
  }).status, "no-match");
  assert.equal(generateInvestmentMatchCandidates({
    source: { sourceText: "Company Ventures issued its report." },
    investments: holdings
  }).best.investmentId, "beta");
  assert.equal(generateInvestmentMatchCandidates({
    source: { sourceText: "Alpha Holdings issued its report." },
    investments: holdings
  }).best.investmentId, "alpha");
});

test("a five-character hyphenated identity matches its unhyphenated spelling with domain corroboration", () => {
  const source = { subject: "Xloop investor update", sender: "founder@xloop.example", sourceText: "Xloop has released its quarterly results." };
  const investment = { id: "xloop", company: "X-Loop", entity: "Example Ventures" };
  const result = generateInvestmentMatchCandidates({ source, investments: [investment, { id: "cash", company: "Cash" }] });
  assert.equal(result.status, "existing-confident");
  assert.equal(result.best.investmentId, "xloop");
  assert.deepEqual(result.best.evidenceTypes, ["sourceBody", "senderDomain"]);
  assert.equal(generateInvestmentMatchCandidates({ source, investments: [investment, { ...investment, id: "trust", entity: "Example Trust" }] }).status, "ambiguous");
  assert.equal(generateInvestmentMatchCandidates({ source: { ...source, sender: "sender@unrelated.example" }, investments: [investment] }).status, "no-match");
  assert.equal(generateInvestmentMatchCandidates({ source, investments: [investment], houseDomains: ["xloop.example"] }).status, "no-match");
});

test("domain corroboration alone and longer source substrings do not create a short identity match", () => {
  const investment = { id: "xloop", company: "X-Loop" };
  const source = { sender: "founder@xloop.example", subject: "Investor update", sourceText: "The axlooping process improved." };
  const result = generateInvestmentMatchCandidates({ source, investments: [investment] });
  assert.equal(result.status, "existing-possible");
  assert.equal(result.best.hasExplicitNameEvidence, false);
  const generic = generateInvestmentMatchCandidates({
    source: { sender: "sender@funds.example", sourceText: "We report on funds." },
    investments: [{ id: "generic", company: "F-Unds" }]
  });
  assert.notEqual(generic.status, "existing-confident");
});

test("the reverse short spelling variant and legal suffix remain supported with a corroborating domain", () => {
  const result = generateInvestmentMatchCandidates({
    source: { sender: "founder@xloop.example", sourceText: "X-Loop reported quarterly results." },
    investments: [{ id: "xloop", company: "Xloop, Inc." }]
  });
  assert.equal(result.status, "existing-confident");
  assert.equal(result.best.investmentId, "xloop");
});
