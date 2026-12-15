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

function createBvBriefSnapshot({ files, readFile, normalizeInvestment, normalizeTask, normalizeProposal,
  filterInvestments, filterTasks, filterProposals, serializeProposal, positionKey, normalizeEntity, intakeConfig, getManualRun,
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
    return { generatedAt:generated.toISOString(), source:"saved-records", brief, text:formatBvConsolidatedBriefText(brief) +
      "\n\nSaved-record snapshot. Includes existing saved tasks only; no reminder synchronization, email check, or delivery was triggered." };
  };
}
module.exports = {createBvBriefSnapshot,readSnapshotRows};
