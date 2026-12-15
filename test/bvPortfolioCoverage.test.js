const test = require("node:test");
const assert = require("node:assert/strict");
const { buildBvPortfolioCoverage } = require("../public/aiUpdateSafety");
const now = new Date("2026-12-15T20:00:00Z");
const row = (company, entity = "Beaman Ventures", status = "Active", assetType = "Private Investment", reportUpdates = []) =>
  ({ latest: { company, entity, status, assetType }, reportUpdates });
const report = date => ({date});

test("coverage is limited to the funded private portfolio of the two owners", () => {
  const watch = row("Watchlist");
  watch.latest.isWatchlistOnly = true;
  const inputs = [
    row("Direct private", "Beaman Ventures", "Funded"),
    row("Private stock", "Lee Beaman", "Active", "Private Stock"),
    row("Fund", "Lee Beaman", "Partially Realized", "Fund"),
    row("Other owner", "Other"),
    row("Public", "Lee Beaman", "Active", "Public Stock"),
    row("Direct property", "Beaman Ventures", "Active", "Real Estate"),
    row("Pipeline", "Beaman Ventures", "Pending"),
    row("Exited", "Beaman Ventures", "Realized"),
    watch, row(""), null
  ];
  const before = JSON.stringify(inputs);
  const result = buildBvPortfolioCoverage(inputs, now);
  assert.deepEqual(result.rows.map(x => x.company), ["Direct private","Fund","Private stock"]);
  assert.equal(result.missing, 3);
  assert.equal(result.recent, 0);
  assert.equal(result.older, 0);
  assert.equal(JSON.stringify(inputs), before);
});

test("latest valid report is used; 90 days is recent and 91 is older", () => {
  const result = buildBvPortfolioCoverage([
    row("Recent", undefined, undefined, undefined, [report("2026-09-16"), report("2026-07-01")]),
    row("Older", undefined, undefined, undefined, [report("2026-09-15"), report("2026-12-16"), report("2026-11-31")]),
    row("Missing", undefined, undefined, undefined, [report("not a date"), report("2027-01-01")]),
    row("Central", undefined, undefined, undefined, [report("2026-12-15T02:00:00Z")])
  ], now);
  assert.deepEqual(result.rows.map(x => [x.company,x.date,x.ageDays,x.coverage]), [
    ["Missing","",null,"missing"],["Older","2026-09-15",91,"older"],
    ["Recent","2026-09-16",90,"recent"],["Central","2026-12-14",1,"recent"]
  ]);
  assert.deepEqual([result.recent,result.older,result.missing], [2,1,1]);
});

test("duplicate company positions are combined only within the same owner", () => {
  const result = buildBvPortfolioCoverage([
    row("Example", "Beaman Ventures", "Funded", "Fund", [report("2026-11-01")]),
    row(" example ", "Beaman Ventures", "Active", "Private Investment", [
      report("2026-11-15"), {date:"2026-12-15",entity:"Lee Beaman"}
    ]),
    row("Example", "Lee Beaman", "Active", "Private Stock", [])
  ], now);
  assert.equal(result.rows.length, 2);
  assert.equal(result.rows.find(x => x.entity === "Beaman Ventures").date, "2026-11-15");
  assert.equal(result.rows.find(x => x.entity === "Lee Beaman").coverage, "missing");
});

test("empty or unavailable records do not fabricate positions", () => {
  for (const input of [[], null, undefined, {}]) {
    const result = buildBvPortfolioCoverage(input, now);
    assert.deepEqual(result.rows, []);
    assert.deepEqual([result.recent,result.older,result.missing], [0,0,0]);
  }
});

test("legacy approved private position appears without claiming funding", () => {
  const result = buildBvPortfolioCoverage([
    row("Legacy approved", "Beaman Ventures", "Approved"),
    row("Approved public stock", "Lee Beaman", "Approved", "Public Stock"),
    row("Unapproved pipeline", "Lee Beaman", "Under Review")
  ], now);
  assert.equal(result.rows.length, 1);
  assert.equal(result.rows[0].company, "Legacy approved");
  assert.equal(result.rows[0].status, "Approved");
  assert.equal(result.rows[0].coverage, "missing");
});
