const test = require("node:test");
const assert = require("node:assert/strict");
const { createBvBriefSnapshot } = require("../services/bvBriefSnapshotService");
const { buildBvConsolidatedBrief, formatBvConsolidatedBriefText } = require("../public/aiUpdateSafety");

const now = new Date("2026-12-19T13:00:00Z");
const intakeConfig = {
  enabled: true, configured: true, allowedSendersConfigured: true,
  automaticMonitoring: { enabled: true, configured: true }
};
const intakeRun = {
  kind: "recovery", status: "completed", finishedAt: "2026-12-16T06:28:17Z",
  progress: { checked: 1, processed: 1, skipped: 0, failed: 0, proposalsCreated: 1 }
};
const health = {
  enabled: true, configured: true, status: "idle", checkpointAt: "2026-12-19T12:45:00Z",
  lastCompletedAt: "2026-12-19T12:45:01Z", configuredSenderCount: 33, lastFinishedSenderCount: 33,
  counts: { checked: 0, processed: 0, skipped: 0, failed: 0, proposalsCreated: 0 }
};
const master = { role: "master-editor", email: "master@example.test" };
const editor = { role: "editor", email: "editor@example.test" };
const manualHeading = "MANUAL INTAKE STATUS (LAST RECORDED RUN)";
const autoHeading = "AUTOMATIC MAILBOX MONITOR";

function fixture(getMonitorHealth) {
  return createBvBriefSnapshot({
    files: { investments: "investments", tasks: "tasks", proposals: "proposals" },
    readFile: () => "[]", normalizeInvestment: row => row, normalizeTask: row => row,
    normalizeProposal: row => row, filterInvestments: rows => rows,
    filterTasks: rows => rows, filterProposals: rows => rows, serializeProposal: row => row,
    positionKey: () => "", normalizeEntity: v => v, intakeConfig: () => intakeConfig,
    getManualRun: () => intakeRun, getMonitorHealth, now: () => now
  });
}

test("master snapshot leads with current automatic health and keeps old manual recovery separate", () => {
  const actual = fixture(() => health)(master).text;
  assert.ok(actual.indexOf(autoHeading) >= 0);
  assert.ok(actual.indexOf(autoHeading) < actual.indexOf(manualHeading));
  assert.ok(actual.indexOf(manualHeading) < actual.indexOf("TASKS REQUIRING ATTENTION"));
  assert.equal(actual.split(autoHeading).length, 2);
  const automatic = actual.slice(actual.indexOf(autoHeading), actual.indexOf(manualHeading));
  const manual = actual.slice(actual.indexOf(manualHeading), actual.indexOf("TASKS REQUIRING ATTENTION"));
  assert.match(automatic, /Checkpoint current within 45 minutes/);
  assert.match(automatic, /Configured exact senders: 33/);
  assert.match(automatic, /checked 0; processed 0; skipped 0; failed 0; proposals staged 0/);
  assert.doesNotMatch(automatic, /Single-source recovery/);
  assert.match(manual, /Single-source recovery/);
  assert.match(manual, /Checked 1; processed 1/);
  assert.match(manual, /not the full inbox/);
  assert.doesNotMatch(manual, /Checkpoint current/);
});

test("stale, failed, unavailable and disabled automatic status are visible without reinterpreting manual success", () => {
  const cases = [
    [() => ({ ...health, checkpointAt: "2026-12-18T12:45:00Z" }), /Checkpoint stale/],
    [() => ({ ...health, status: "error" }), /Failed — attention required/],
    [() => { throw Error("private diagnostic"); }, /Monitoring status unavailable/],
    [() => ({ ...health, enabled: false }), /Automatic monitoring disabled; manual intake history is shown separately below/]
  ];
  for (const [getHealth, pattern] of cases) {
    const output = fixture(getHealth)(master).text;
    assert.match(output.slice(output.indexOf(autoHeading), output.indexOf(manualHeading)), pattern);
    assert.match(output.slice(output.indexOf(manualHeading)), /Single-source recovery/);
    assert.doesNotMatch(output, /private diagnostic/);
  }
});

test("editor and client previews do not receive automatic-poll scope or run totals", () => {
  let calls = 0;
  const output = fixture(() => { calls++; return health; })(editor).text;
  assert.equal(calls, 0);
  assert.doesNotMatch(output, /AUTOMATIC MAILBOX MONITOR|Configured exact senders: 33|Checkpoint current/);
  assert.match(output, /MANUAL INTAKE STATUS \(LAST RECORDED RUN\)/);
  assert.match(output, /Current automatic poll health is not included in this view/);
  const client = formatBvConsolidatedBriefText(buildBvConsolidatedBrief({intakeConfig,intakeRun},now));
  assert.match(client, /Current automatic poll health is not included in this view/);
  assert.doesNotMatch(client, /AUTOMATIC MAILBOX MONITOR/);
});
