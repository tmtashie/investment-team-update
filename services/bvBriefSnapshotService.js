const fs = require("node:fs");
const {normalizeSenderList,senderAllowlistOutcome}=require("./aiEmailIntakeService");
const {isHouseDomain}=require("./investmentMatchService");
const {parseSenderInvestmentScopes,parseSharedAdvisorSenders,parseReportReviewSubjects}=require("./senderInvestmentScopeService");
const { buildBvPortfolioCoverage, bvReportingReviewLane, buildBvFollowUpQueue, buildBvConsolidatedBrief, formatBvConsolidatedBriefText, reportCalendarDate } = require("../public/aiUpdateSafety");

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
  if (!health.enabled) return lines.concat("Automatic monitoring disabled; manual intake history is shown separately below.").join("\n");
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
  if (Number.isSafeInteger(health.configuredSenderCount) && health.configuredSenderCount >= 0) {
    lines.push("Configured exact senders: " + health.configuredSenderCount + ".");
    if (completed && Number.isSafeInteger(health.lastFinishedSenderCount) && health.lastFinishedSenderCount >= 0) {
      lines.push("Last finished run sender count: " + health.lastFinishedSenderCount + ".");
      if (health.configuredSenderCount !== health.lastFinishedSenderCount) lines.push("Sender count changed since the last finished run. Await a new run; no historical coverage is inferred.");
    } else lines.push("Last finished run sender count unavailable.");
  }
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

// Reuse the briefing's latest-record, company/entity grouping for the
// sender coverage audit. Historical contacts are not presumed current.
function buildBvPortfolioRecords(investments,{positionKey,normalizeEntity}) {
  const groups = new Map();
  for (const investment of investments) {
    const key = positionKey(investment);
    if (!key) continue;
    const siblings = groups.get(key) || [];
    siblings.push(investment);
    groups.set(key,siblings);
  }
  return [...groups.values()].map(siblings => {
    siblings.sort((a,b) => Date.parse(b.createdAt) - Date.parse(a.createdAt));
    const latest = siblings[0];
    return {
      latest: {...latest,entity:normalizeEntity(latest.entity),status:coverageStatus(latest.status)},
      reportUpdates:siblings.flatMap(investment => (investment.reportUpdates || []).map(report=>({
        ...report,entity:normalizeEntity(investment.entity)
      })))
    };
  });
}

function normalizeAuditContact(value) {
  const email=typeof value==="string" ? value.trim().toLowerCase() : "";
  return email.length<=320 && /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email) ? email : "";
}
// Consumer mail domains are held for separate identity verification, not prohibited by the intake rules.
const CONSUMER_EMAIL_DOMAINS=new Set(["gmail.com","googlemail.com","icloud.com","me.com","mac.com","outlook.com","hotmail.com","live.com","msn.com","yahoo.com","aol.com","proton.me","protonmail.com"]);
function buildBvSenderCoverage(records,{allowedSenders="",allowedDomains="",houseDomains="",senderInvestmentScopes="",sharedAdvisorSenders="",reportReviewSubjects=""}={},now=new Date()) {
  const senders=normalizeSenderList(allowedSenders), domains=normalizeSenderList(allowedDomains);
  const exactSenders=new Set(senders.filter(normalizeAuditContact));
  const restricted=parseSenderInvestmentScopes(senderInvestmentScopes);
  const advisors=parseSharedAdvisorSenders(sharedAdvisorSenders);
  if ([...advisors].some(email=>restricted.has(email))) throw new Error("Conflicting sender policies.");
  const reviewRules=parseReportReviewSubjects(reportReviewSubjects,{exactSenders,holdingScopes:restricted,sharedAdvisors:advisors});
  for(const email of reviewRules.keys())if(!senderAllowlistOutcome(email,senders,domains).allowed)
    throw new Error("Report-review contact is outside the configured sender/domain scope.");

  const scope=buildBvPortfolioCoverage(records,now);
  const key=(company,entity)=>entity+"|"+String(company||"").trim().toLowerCase();
  const latestByPosition=new Map(records.map(({latest})=>[key(latest.company,latest.entity),latest]));
  // Only active rules count. Index by exact saved ID, never by company name
  // or across a replacement record. Do not expose configured addresses or IDs.
  const scopedCountById=new Map(),reviewCountById=new Map();
  for (const [email, ids] of restricted) {
    if (!exactSenders.has(email) || !senderAllowlistOutcome(email,senders,domains).allowed) continue;
    const map=reviewRules.has(email)?reviewCountById:scopedCountById;
    for (const id of ids) map.set(id,(map.get(id)||0)+1);
  }
  const rows=scope.rows.map(position=>{
    const latest=latestByPosition.get(key(position.company,position.entity));
    const contactEmail=normalizeAuditContact(latest?.contactEmail);
    const allowlist=senderAllowlistOutcome(contactEmail,senders,domains);
    const status=!contactEmail ? "missing-contact" : !exactSenders.has(contactEmail) ? "not-approved" :
      allowlist.allowed ? "approved-contact" : "domain-blocked";
    const restrictedIds=restricted.get(contactEmail);
    const contactPolicy=!contactEmail ? "none" : reviewRules.has(contactEmail) ?
      (restrictedIds?.has(latest?.id) ? "review-only-this-holding" : "review-only-elsewhere") : restrictedIds ?
      (restrictedIds.has(latest?.id) ? "restricted-to-this-holding" : "restricted-elsewhere") :
      advisors.has(contactEmail) ? "shared-advisor" : "standard";
    const scopedSenderCount=scopedCountById.get(latest?.id)||0,reviewOnlySenderCount=reviewCountById.get(latest?.id)||0;
    const routingStatus=scopedSenderCount>0 || (status==="approved-contact" && contactPolicy==="standard") ? "configured-route" :
      reviewOnlySenderCount>0 ? "report-review-only" : status==="approved-contact" && contactPolicy==="shared-advisor" ? "shared-advisor-only" : "no-known-route";
    const domainPermitted=Boolean(contactEmail) && allowlist.domainMatch;
    const internalContact=Boolean(contactEmail) && isHouseDomain(contactEmail,houseDomains);
    const consumerEmailContact=Boolean(contactEmail) && CONSUMER_EMAIL_DOMAINS.has(contactEmail.split("@").pop());
    return {company:position.company,entity:position.entity,contactEmail,status,domainPermitted,internalContact,consumerEmailContact,
      contactPolicy,scopedSenderCount,reviewOnlySenderCount,routingStatus,reportingReviewLane:bvReportingReviewLane(position),reportCoverage:position.coverage,lastReportDate:position.date,positionStatus:position.status};
  });
  const expansionReview=buildBvExpansionReview(rows);
  return {day:scope.day,source:"latest-saved-contact",approvedSenderCount:exactSenders.size,automaticSenderCount:exactSenders.size-reviewRules.size,reportReviewSenderCount:reviewRules.size,expansionReview,
    domainRuleConfigured:domains.length>0,total:rows.length,
    counts:Object.fromEntries(["approved-contact","not-approved","domain-blocked","missing-contact"].map(status=>[status,rows.filter(row=>row.status===status).length])),
    routingCounts:Object.fromEntries(["configured-route","report-review-only","shared-advisor-only","no-known-route"].map(status=>[status,rows.filter(row=>row.routingStatus===status).length])),
    rows:rows.sort((a,b)=>a.entity.localeCompare(b.entity)||a.company.localeCompare(b.company))};
}

// Dedupe the exact saved addresses proposed for human review. Rank only by
// recorded reporting gaps, not investment urgency or size. Domain-blocked
// addresses are explicitly held out; never suggest changing that safeguard.
function buildBvExpansionReview(rows) {
  const unique=new Map(), blocked=new Set(), internal=new Set(), consumer=new Set(), policyHeld=new Set(), reportingLaneHeld=new Set(rows.filter(row=>row.contactEmail && row.reportingReviewLane!=="private-report-review").map(row=>row.contactEmail));
  for (const row of rows) {
    if (row.status!=="not-approved" || !row.contactEmail || row.routingStatus==="report-review-only") continue;
    if (reportingLaneHeld.has(row.contactEmail)) continue;
    if (!row.domainPermitted) { blocked.add(row.contactEmail); continue; }
    if (row.internalContact) { internal.add(row.contactEmail); continue; }
    if (row.consumerEmailContact) { consumer.add(row.contactEmail); continue; }
    if (row.contactPolicy!=="standard") { policyHeld.add(row.contactEmail); continue; }
    const item=unique.get(row.contactEmail)||{email:row.contactEmail,positions:[],missing:0,older:0,recent:0};
    item.positions.push({company:row.company,entity:row.entity,reportCoverage:row.reportCoverage,
      lastReportDate:row.lastReportDate,positionStatus:row.positionStatus});
    if (["missing","older","recent"].includes(row.reportCoverage)) item[row.reportCoverage]++;
    unique.set(row.contactEmail,item);
  }
  const candidates=[...unique.values()].sort((a,b)=>b.missing-a.missing||b.older-a.older||
    b.positions.length-a.positions.length||a.email.localeCompare(b.email));
  return {candidateCount:candidates.length,domainHeldCount:blocked.size,internalHeldCount:internal.size,consumerHeldCount:consumer.size,policyHeldCount:policyHeld.size,reportingLaneHeldCount:[...reportingLaneHeld].filter(email=>rows.some(row=>row.contactEmail===email&&row.status==="not-approved")).length,candidates};
}

// This section is metadata-only, limited to preserved skipped sources and
// never treats a subject as an actual obligation, amount or portfolio fact.
function formatPreservedSourceBrief(result) {
  const lines = ["","PRESERVED CORRESPONDENCE — REVIEW REQUIRED"];
  if (!result || !Array.isArray(result.messages)) return lines.concat("Source review availability unknown; do not infer that there are no notices.").join("\n");
  const labels = {"funding-action":"Possible funding notice","fund-notice":"Possible fund notice","portfolio-report":"Possible portfolio report","potential-opportunity":"Possible investment opportunity — inspect source"};
  const labelFor=row=>labels[row?.attention?.kind] || (row?.attention?.kind==="inspection-hold"&&["Possible decision document — inspect original separately","Possible investment opportunity from a holding-scoped sender — inspect only"].includes(row.attention.label)?row.attention.label:"");
  const rows = result.messages.filter(row=>Boolean(labelFor(row))).slice(0,20);
  if (!rows.length) lines.push("No matching preserved skipped notices in the available 30-day review list.");
  for (const row of rows) {
    const subject = String(row.subject||"").replace(/[\u0000-\u001f\u007f]+/g," ").trim().slice(0,220);
    const date = Number.isFinite(Date.parse(row.receivedDateTime)) ? new Date(row.receivedDateTime).toISOString().slice(0,10) : "date unavailable";
    lines.push(labelFor(row)+" ("+date+" UTC): "+(subject||"Untitled source"));
  }
  if (result.partial || result.messages.length>20) lines.push("Review list is bounded and may omit additional preserved sources.");
  lines.push("Subject cues only; verify the original documents and claims in the AI Update Inbox. No payment, task or portfolio change is authorized.");
  return lines.join("\n");
}

function createBvBriefSnapshot({ files, readFile, normalizeInvestment, normalizeTask, normalizeProposal,
  filterInvestments, filterTasks, filterProposals, serializeProposal, positionKey, normalizeEntity, intakeConfig, getManualRun, getMonitorHealth, getHistoricalAttention,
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
    const records = buildBvPortfolioRecords(filterInvestments(investments,user),{positionKey,normalizeEntity});
    const coverage = buildBvPortfolioCoverage(records,generated);
    const followUp = buildBvFollowUpQueue(coverage,filterTasks(tasks,user,investments).map(task=>({...task,entity:normalizeEntity(task.entity)})),generated);
    const authorizedProposals = filterProposals(proposals,user,investments).map(proposal=>serializeProposal(proposal,investments));
    const brief = buildBvConsolidatedBrief({proposals:authorizedProposals,coverage,records,followUp,intakeConfig:intakeConfig(),
      intakeRun:getManualRun(user)},generated);
    if (!brief.ready) throw new Error("Briefing is incomplete.");
    let monitorText = "";
    if (user.role === "master-editor" && typeof getMonitorHealth === "function") {
      let health;
      try { health = getMonitorHealth(); } catch { health = null; }
      monitorText = formatAutomaticMonitorBrief(health,generated);
    }
    let attentionText = "";
    if (user.role === "master-editor" && typeof getHistoricalAttention === "function") {
      let attention;
      try { attention = getHistoricalAttention(user,generated); } catch { attention = null; }
      attentionText = "\n" + formatPreservedSourceBrief(attention);
    }
    return { generatedAt:generated.toISOString(), source:"saved-records", brief, text:formatBvConsolidatedBriefText(brief,{automaticMonitorText:monitorText}) + attentionText +
      "\n\nSaved-record snapshot. Includes existing saved tasks only; no reminder synchronization, email check, or delivery was triggered." };
  };
}
module.exports = {createBvBriefSnapshot,readSnapshotRows,formatAutomaticMonitorBrief,buildBvPortfolioRecords,buildBvSenderCoverage,formatPreservedSourceBrief};
