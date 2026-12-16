const fs = require("node:fs");
const { buildBvPortfolioCoverage, buildBvFollowUpQueue, buildBvConsolidatedBrief, formatBvConsolidatedBriefText, reportCalendarDate } = require("../public/aiUpdateSafety");

// Never use the application's migration-writing or fallback-to-empty readers here.
function readSnapshotRows(file, readFile = fs.readFileSync) {
  const rows = JSON.parse(readFile(file, "utf8"));
  if (!Array.isArray(rows) || rows.some(row => !row || typeof row !== "object" || Array.isArray(row) || typeof row.id !== "string" || !row.id.trim())) {
    throw new Error("Invalid saved records.");
  }
  if (new Set(rows.map(row => row.id)).size !== rows.length) throw new Error("Duplicate saved record IDs.");
  return rows;
}

function coverageStatus(status) {
  const key = String(status || "").trim().toLowerCase().replace(/[-_\s]+/g,"");
  return ({approved:"Approved",funded:"Funded",active:"Active",partiallyrealized:"Partially Realized",partialrealized:"Partially Realized"})[key] || status;
}

// Report mailbox freshness, not full portfolio coverage. Automatic-poller
// totals span the configured sender scope, so only Master Editors see them.
function formatAutomaticMonitorBrief(health, now = new Date()) {
  const lines = ["", "AUTOMATIC MAILBOX MONITOR"];
  const date = value => typeof value === "string" && Number.isFinite(Date.parse(value)) && Date.parse(value) <= now.getTime() ? new Date(value).toISOString() : "";
  if (!health) return lines.concat("Monitoring status unavailable; no current coverage can be inferred.").join("\n");
  if (!health.enabled) return lines.concat("Automatic monitoring disabled; manual intake status is shown above.").join("\n");
  if (!health.configured) return lines.concat("Automatic monitoring needs configuration; no current coverage can be inferred.").join("\n");
  const checkpoint = date(health.checkpointAt);
  const fresh = checkpoint && now.getTime() - Date.parse(checkpoint) <= 45 * 60000;
  const completed = date(health.lastCompletedAt);
  const state = health.lockActive || health.status === "running" ? "In progress" :
    health.status === "error" ? "Failed — attention required" :
    health.backlogRemaining || health.status === "catching-up" ? "Catching up — backlog remains" :
    health.status === "idle" && fresh ? "Checkpoint current within 45 minutes" :
    health.status === "idle" && checkpoint ? "Checkpoint stale — attention required" :
    "No confirmed current checkpoint";
  lines.push("15-minute restricted sender monitoring • " + state + ".");
  if (checkpoint) lines.push("Last completed coverage checkpoint (UTC): " + checkpoint + ".");
  if (completed && !health.lockActive && health.status !== "running") {
    const count = key => Number.isSafeInteger(health.counts?.[key]) && health.counts[key] >= 0 ? health.counts[key] : "unknown";
    lines.push("Last finished run (UTC): " + completed + " — checked " + count("checked") + "; processed " + count("processed") + "; skipped " + count("skipped") + "; failed " + count("failed") + "; proposals staged " + count("proposalsCreated") + ".");
  }
  const retry = date(health.nextRetryAt);
  // A future retry is not evidence of a successful run; only report its presence.
  if (health.status === "error" && health.nextRetryAt && !retry) lines.push("Retry is pending or its timing is unavailable.");
  lines.push("Mailbox coverage is limited to eligible approved senders and the configured folder; a current checkpoint does not establish full portfolio reporting coverage.");
  return lines.join("\n");
}

function createBvBriefSnapshot({ files, readFile, normalizeInvestment, normalizeTask, normalizeProposal,
  filterInvestments, filterTasks, filterProposals, serializeProposal, positionKey, normalizeEntity, intakeConfig, getManualRun, getMonitorHealth,
  now = () => new Date() }) {
  return function snapshot(user) {
    if (!user?.email || !["editor","master-editor"].includes(user.role)) throw new Error("Operating editor required.");
    const generated = now();
    if (!reportCalendarDate(generated.toISOString())) throw new Error("Invalid snapshot date.");
    // All reads and calculations are synchronous: no mailbox calls, task sync, or writes.
    const rawInvestments = readSnapshotRows(files.investments,readFile);
    if (rawInvestments.some(row => !row.createdAt || !Number.isFinite(Date.parse(row.createdAt)))) throw new Error("Investment chronology unavailable.");
    const investments = rawInvestments.map(normalizeInvestment);
    const tasks = readSnapshotRows(files.tasks,readFile).map(normalizeTask);
    const proposals = readSnapshotRows(files.proposals,readFile).map(raw => ({
      ...normalizeProposal(raw),
      // Normalization may default missing creation dates to now. Do not turn undated records into today's news.
      createdAt: reportCalendarDate(raw.createdAt) ? raw.createdAt : ""
    }));
    const groups = new Map();
    for (const investment of filterInvestments(investments,user)) {
      const key = positionKey(investment);
      if (!key) continue;
      const siblings = groups.get(key) || [];
      siblings.push(investment);
      groups.set(key,siblings);
    }
    const records = [...groups.values()].map(siblings => {
      siblings.sort((a,b) => Date.parse(b.createdAt) - Date.parse(a.createdAt));
      const latest = siblings[0];
      return {
        latest: {...latest,entity:normalizeEntity(latest.entity),status:coverageStatus(latest.status)},
        reportUpdates:siblings.flatMap(investment => (investment.reportUpdates || []).map(report=>({
          ...report,entity:normalizeEntity(investment.entity)
        })))
      };
    });
    const coverage = buildBvPortfolioCoverage(records,generated);
    const followUp = buildBvFollowUpQueue(coverage,filterTasks(tasks,user,investments).map(task=>({...task,entity:normalizeEntity(task.entity)})),generated);
    const authorizedProposals = filterProposals(proposals,user,investments).map(proposal=>serializeProposal(proposal,investments));
    const brief = buildBvConsolidatedBrief({proposals:authorizedProposals,coverage,followUp,intakeConfig:intakeConfig(),
      intakeRun:getManualRun(user)},generated);
    if (!brief.ready) throw new Error("Briefing is incomplete.");
    let monitorText = "";
    if (user.role === "master-editor" && typeof getMonitorHealth === "function") {
      let health;
      try { health = getMonitorHealth(); } catch { health = null; }
      monitorText = "\n" + formatAutomaticMonitorBrief(health,generated);
    }
    return { generatedAt:generated.toISOString(), source:"saved-records", brief, text:formatBvConsolidatedBriefText(brief) + monitorText +
      "\n\nSaved-record snapshot. Includes existing saved tasks only; no reminder synchronization, email check, or delivery was triggered." };
  };
}
module.exports = {createBvBriefSnapshot,readSnapshotRows,formatAutomaticMonitorBrief};
