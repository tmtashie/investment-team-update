const test = require("node:test");
const assert = require("node:assert/strict");
const { buildApprovedMaterialDevelopmentsReportUpdate: buildReport } = require("../services/aiUpdateProposalApplyService");
const { reportCalendarDate, reportSourceUrl } = require("../public/aiUpdateSafety");

const APPROVED = "2026-12-05T20:00:00Z";
function fact(field, value, sourceEvidence, extra = {}) {
  return { field, value, sourceEvidence, evidenceStatus: "verified", ...extra };
}

function report(facts, investment = {}, { sourceDate = APPROVED, documents = [] } = {}) {
  return buildReport({ id: "proposal", sourceType: "Email", sourceDate, extractedData: { facts }, documents },
    "reviewer@example.test", APPROVED, investment);
}

test("invoice and portfolio source dates use Central Time and keep calendar dates intact", () => {
  assert.equal(reportCalendarDate("2026-12-01"), "2026-12-01");
  assert.equal(reportCalendarDate("2026-12-01T05:59:00Z"), "2026-11-30");
  assert.equal(reportCalendarDate("2026-12-01T06:00:00Z"), "2026-12-01");
  assert.equal(reportCalendarDate("2026-07-01T05:00:00Z"), "2026-07-01");
  assert.equal(reportCalendarDate("2026-12-01T00:15:00+02:00"), "2026-11-30");
  for (const value of ["2026-02-30", "2026-02-30T15:00:00Z", "2026-12-01T01:00:00", "","today"]) {
    assert.equal(reportCalendarDate(value), "");
  }
  const missing = report([fact("cash", "0", "Cash balance was 0.")], {}, { sourceDate: "" });
  assert.equal(missing.date, "");
  assert.equal(missing.aiSourceDate, "");
  assert.equal(missing.aiApprovedAt, APPROVED);
  assert.equal(missing.aiMetrics[0].value, "0");
});

test("runway is calculated only for compatible, unambiguous cash and monthly burn", () => {
  const cash = fact("cash", "€2.4 million", "Cash balance was €2.4 million.");
  const burn = fact("burn rate", "€150k", "Cash burn per month was €150k.");
  assert.equal(report([cash, burn]).aiMetrics.find((item) => item.key === "calculatedRunway").value, "16");
  for (const incompatible of [
    [cash, { ...burn, value: "$150k" }],
    [cash, { ...burn, value: "€0" }],
    [cash, { ...burn, factType: "forecast" }],
    [{ ...cash, period: "Q1" }, { ...burn, period: "Q2" }],
    [cash, burn, { ...burn, value: "€250k" }],
    [cash, fact("annual burn", "€150k", "Annual burn was €150k.")]
  ]) {
    assert.equal(report(incompatible).aiMetrics.some((item) => item.key === "calculatedRunway"), false);
  }
});

test("expected MOIC is separate and a company-wide estimate does not imply a stake multiple", () => {
  const investment = { amount: "100000", officialValue: "125000", internalValue: "120000", currency: "USD" };
  const estimates = [
    fact("valuation", "$150,000", "Management estimates the whole company is worth $150,000."),
    fact("officialValue", "$125,000", "The official valuation on record is $125,000."),
    fact("internalValue", "$120,000", "Internal valuation on record is $120,000.")
  ];
  const first = report(estimates, investment);
  assert.deepEqual(first.aiMetrics.map((item) => item.key), ["estimatedValuation", "officialValue", "internalValue"]);
  assert.equal(first.expectedMoic, null);
  const expected = fact("MOIC", "2.1x", "Expected MOIC is 2.1x.");
  assert.equal(report([...estimates, expected], investment).expectedMoic, 2.1);
  assert.equal(report([...estimates, expected, { ...expected, value: "3.2x" }], investment).expectedMoic, null);
});

test("prior periods, different currencies and unsupported observations cannot create a comparison", () => {
  const prior = report([
    fact("revenue", "$50,000", "Monthly revenue was $50,000.", { period: "November 2026" }),
    fact("MRR", "€10,000", "MRR was €10,000.")
  ], {}, { sourceDate: "2026-11-30" });
  const next = report([
    fact("revenue", "$150,000", "Annual revenue was $150,000.", { period: "FY 2026" }),
    fact("MRR", "$11,000", "MRR was $11,000."),
    fact("cash", "$1 million", "Claim without verified context.", { evidenceStatus: "unresolved" })
  ], { reportUpdates: [prior] });
  assert.equal(next.aiMetrics.length, 2);
  assert.ok(next.aiMetrics.every((item) => item.previousValue === undefined && item.changePercent === undefined));
});

test("source links allow only stored files and genuine HTTPS Outlook origins", () => {
  assert.equal(reportSourceUrl("/uploads/file-1.pdf"), "/uploads/file-1.pdf");
  assert.equal(reportSourceUrl("https://outlook.office.com/mail/item"), "https://outlook.office.com/mail/item");
  for (const value of [
    "/uploads/..", "/uploads/%2e%2e", "javascript:alert(1)", "//outlook.office.com/mail",
    "https://outlook.office.com.example.test/mail", "https://user@outlook.office.com/mail"
  ]) {
    assert.equal(reportSourceUrl(value), "");
  }
});

test("a source comparison never borrows amounts from a different metric in the same sentence", () => {
  const mixed = "Revenue reached $660,000 and cash was $400,000 compared with $600,000 last month.";
  const result = report([fact("revenue", "$660,000", mixed)]);
  assert.equal(result.aiMetrics[0].previousValue, undefined);
  assert.equal(result.aiMetrics[0].changePercent, undefined);
});

test("a conditional or company-wide management estimate does not imply a stake value or MOIC", () => {
  const { sourceStakeEstimates } = require("../services/investorReportMetrics");
  for (const line of [
    "Management estimates that the company is worth $165,000.",
    "Management estimates that Beaman Ventures' ownership stake could be worth $165,000 if the deal closes.",
    "Management did not estimate that Beaman Ventures' ownership stake is worth $165,000.",
    "Management estimates $165,000 in revenue. Our stake is worth discussing."
  ]) {
    assert.deepEqual(sourceStakeEstimates(line), []);
  }
});
