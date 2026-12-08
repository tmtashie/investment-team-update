const { reportCalendarDate, reportSourceUrl } = require("../public/aiUpdateSafety");
const { appendCalculatedRunway, buildInvestorReportMetrics, expectedMoicFromMetrics } = require("./investorReportMetrics");

function cleanString(value, maxLength = 2000) {
  return String(value || "").trim().slice(0, maxLength);
}

function normalizeEvidenceDevelopment(item) {
  return {
    category: cleanString(item && item.category, 120),
    summary: cleanString(item && item.summary, 1000),
    sourceEvidence: cleanString(item && item.sourceEvidence, 1000),
    sourcePage: cleanString(item && item.sourcePage, 40),
    confidence: Number((item && item.confidence) || 0) || 0,
    riskLevel: cleanString(item && item.riskLevel, 40),
    importance: cleanString(item && item.importance, 40),
    evidenceStatus: cleanString(item && item.evidenceStatus, 40),
    verification: item && item.verification && typeof item.verification === "object"
      ? item.verification
      : {}
  };
}

function verifiedMaterialDevelopmentsFromProposal(proposal) {
  const extractedData = proposal && proposal.extractedData && typeof proposal.extractedData === "object"
    ? proposal.extractedData
    : {};
  return (Array.isArray(extractedData.materialDevelopments) ? extractedData.materialDevelopments : [])
    .filter((item) => cleanString(item && item.evidenceStatus).toLowerCase() === "verified")
    .map(normalizeEvidenceDevelopment)
    .filter((item) => item.summary && item.sourceEvidence);
}

function getProposalSourceFilename(proposal) {
  const extractedData = proposal && proposal.extractedData && typeof proposal.extractedData === "object"
    ? proposal.extractedData
    : {};
  const source = extractedData.source && typeof extractedData.source === "object"
    ? extractedData.source
    : {};
  const document = Array.isArray(proposal && proposal.documents) ? proposal.documents[0] : null;
  return cleanString(source.filename || (document && document.name) || proposal.sourceIdentifier, 500);
}

function getReportSourceMaterials(proposal) {
  const documents = Array.isArray(proposal.documents) ? proposal.documents : [];
  return documents.filter(Boolean).map((document) => ({
    name: cleanString(document.name, 500),
    url: reportSourceUrl(document.url),
    preservationStatus: cleanString(document.preservationStatus, 80),
    reason: cleanString(document.reason, 1000)
  })).filter((document) => document.name || document.url);
}

function buildMaterialDevelopmentNotes(developments, proposal, approvedAt, approver) {
  const header = [
    `AI update proposal: ${cleanString(proposal && proposal.id, 120)}`,
    `Approved by: ${cleanString(approver, 240) || "Unknown"}`,
    `Approved at: ${approvedAt}`,
    `Source: ${cleanString(proposal && proposal.sourceType, 80) || "Unknown"}${getProposalSourceFilename(proposal) ? ` - ${getProposalSourceFilename(proposal)}` : ""}`
  ].join("\n");
  const evidence = developments
    .map((item) => {
      const page = item.sourcePage ? `Page ${item.sourcePage}: ` : "";
      const confidence = item.confidence ? ` Confidence: ${item.confidence}%.` : "";
      return `- ${item.summary}\n  Evidence: ${page}${item.sourceEvidence}${confidence}`;
    })
    .join("\n");
  return `${header}\n\nVerified material developments:\n${evidence}`;
}

function buildApprovedMaterialDevelopmentsReportUpdate(proposal, approver, approvedAt, investment = {}) {
  const developments = verifiedMaterialDevelopmentsFromProposal(proposal);
  const sourceDate = cleanString(proposal.sourceDate, 80);
  const date = reportCalendarDate(sourceDate);
  const metrics = buildInvestorReportMetrics(proposal, investment, date);
  if (!developments.length && !metrics.length) return null;
  appendCalculatedRunway(metrics);
  const expectedMoic = expectedMoicFromMetrics(metrics, investment);
  const source = proposal.extractedData?.source || {};
  const materials = getReportSourceMaterials(proposal);
  const sourceFilename = getProposalSourceFilename(proposal);
  const metricSummary = metrics.map((metric) => `• ${metric.label}: ${metric.value}${metric.unit === "months" ? " months" : ""}`).join("\n");
  const summary = developments.map((item) => `• ${item.summary}`).join("\n") || metricSummary;
  const periods = [...new Set(metrics.filter((metric) => metric.role !== "prior").map((metric) => metric.period).filter(Boolean))];

  return {
    date,
    type: "AI Material Developments",
    title: cleanString(proposal.subject, 500) || (sourceFilename ? `AI update from ${sourceFilename}` : "AI-approved investor update"),
    reportPeriod: periods.length === 1 ? periods[0] : "",
    sourceType: cleanString(proposal && proposal.sourceType, 80),
    summary,
    originalNotes: buildMaterialDevelopmentNotes(developments, proposal, approvedAt, approver),
    aiSummary: summary,
    keyWins: developments
      .filter((item) => /customer|win|sales|progress|operational|operations|r&d|rd|financing|capital/i.test(item.category))
      .map((item) => `• ${item.summary}`)
      .join("\n"),
    keyRisks: developments
      .filter((item) => /risk|concern|delay|issue/i.test(item.category))
      .map((item) => `• ${item.summary}`)
      .join("\n"),
    keyMetrics: metricSummary || developments
      .filter((item) => /\d/.test(item.summary))
      .map((item) => `• ${item.summary}`)
      .join("\n"),
    attachmentLink: materials.find((document) => document.url)?.url || "",
    aiMetrics: metrics,
    expectedMoic,
    expectedMoicBasis: expectedMoic === null ? "" : metrics.some((metric) => metric.key === "expectedMoic" && metric.role !== "prior")
      ? "Source-reported expectation" : "Management's estimated stake value divided by invested capital",
    aiSourceDate: date ? sourceDate : "",
    aiSourceSentAt: reportCalendarDate(source.sentDateTime) ? source.sentDateTime : "",
    aiSourceText: cleanString(source.originalText, 60000),
    aiSourceTextIsExcerpt: Boolean(source.originalTextIsExcerpt),
    aiSourceUrl: reportSourceUrl(source.webLink),
    aiSourceMaterials: materials,
    sourceUpdateId: cleanString(proposal && proposal.id, 120),
    aiProposalId: cleanString(proposal && proposal.id, 120),
    aiApprovedBy: cleanString(approver, 240),
    aiApprovedAt: approvedAt,
    aiSourceFilename: sourceFilename,
    aiSourceIdentifier: cleanString(proposal && proposal.sourceIdentifier, 1000),
    aiMaterialDevelopments: developments
  };
}

function applyApprovedAiUpdateProposalToInvestment({
  proposal,
  investment,
  approver,
  approvedAt,
  updateInvestment,
  normalizeStructuredRows,
  priorReports
}) {
  const existing = (Array.isArray(investment?.reportUpdates) ? investment.reportUpdates : [])
    .find((report) => proposal.id && report.aiProposalId === proposal.id);
  const reportContext = priorReports ? { ...investment, reportUpdates: priorReports } : investment || {};
  const update = existing || buildApprovedMaterialDevelopmentsReportUpdate(proposal, approver, approvedAt, reportContext);
  if (!update) {
    return {
      applied: false,
      message: "Approval recorded. No verified metrics or material developments were available to append to the live investment.",
      appendedReportUpdate: null,
      ignoredProposedChanges: Array.isArray(proposal && proposal.proposedChanges)
        ? proposal.proposedChanges.length
        : 0
    };
  }
  if (!investment || !investment.id) {
    return {
      applied: false,
      message: "Approval recorded, but no matched live investment was found for the material development update.",
      appendedReportUpdate: null,
      ignoredProposedChanges: Array.isArray(proposal && proposal.proposedChanges)
        ? proposal.proposedChanges.length
        : 0
    };
  }

  const currentRows = typeof normalizeStructuredRows === "function"
    ? normalizeStructuredRows(investment.reportUpdates)
    : Array.isArray(investment.reportUpdates)
      ? investment.reportUpdates
      : [];
  const updated = existing || updateInvestment(investment.id, {
    reportUpdates: [update, ...currentRows]
  });

  return {
    applied: Boolean(updated),
    message: updated
      ? "Approval recorded. Verified evidence was saved in the company report."
      : "Approval recorded, but the live investment update could not be written.",
    investmentId: investment.id,
    appendedReportUpdate: update,
    ignoredProposedChanges: Array.isArray(proposal && proposal.proposedChanges)
      ? proposal.proposedChanges.length
      : 0
  };
}

module.exports = {
  applyApprovedAiUpdateProposalToInvestment,
  buildApprovedMaterialDevelopmentsReportUpdate,
  verifiedMaterialDevelopmentsFromProposal
};
