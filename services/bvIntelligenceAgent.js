"use strict";

// Initial deterministic relevance gate. Ambiguous messages, forwarded threads,
// attachments and evidence of material change go through the full analysis path.
function evaluateEmailRelevance({ message = {}, bodyText = "" } = {}) {
  const subject = String(message.subject || "").trim();
  const body = String(bodyText || "").trim();
  const analyze = { decision: "analyze", reason: "Full investment relevance analysis required." };
  if (!/^re:\s*(?:introduction|intro)\s*(?:[–—:\-]|$)/i.test(subject) ||
      /\b(?:fwd?|forwarded):/i.test(subject) ||
      !String(message.body || "").trim() || !body || body.length > 1200 ||
      message.hasAttachments ||
      ["attachments", "pdfAttachments", "unresolvedAttachments", "skippedAttachments"].some(key => Array.isArray(message[key]) && message[key].length)) {
    return analyze;
  }
  // Do not treat ordinary company descriptions as offers, but never suppress a
  // legitimate financing/update signal just because the subject is an intro.
  const materialEvidence = /\$|\b\d+(?:\.\d+)?\s*%|\b(?:invest(?:ment|or|ing|ed)?s?|fundrais\w*|fund(?:ing|ed|s)?|financ\w*|capital|loan|credit\s+(?:line|facility)|line\s+of\s+credit|debt|equity|valuation|term\s+sheet|securit\w*|commitment|allocation|subscription|revenue|ebitda|mrr|arr|runway|cash|profit|loss|sales?|sold|units?\s+sold|order\w*|launch\w*|partner\w*|contract\w*|customer\w*|shipment\w*|deployment\w*|distribution\w*|dividend\w*|acquisition\w*|merger\w*|liquidity|board|milestone\w*|risk\w*|resign\w*|appoint\w*|terminat\w*|default\w*|bankrupt\w*|quarterly|material\s+update|shareholder\w*|rais(?:e|ing|ed)|deal|opportunit\w*|extension|agreement|deadline|approved|signed|closed)\b/i;
  if (materialEvidence.test(subject + "\n" + body)) return analyze;
  const introduction = /\b(?:appreciate|thanks?|thank\s+you)\b[^.!?\n]{0,70}\b(?:intro|introduction|connecting|connection)\b|\b(?:great|nice|pleased)\s+to\s+(?:connect|meet)\b/i;
  const scheduling = /\b(?:availability|available|schedule|find\s+a\s+time|set\s+up\s+a\s+(?:call|meeting)|connect\s+on|time\s+to\s+(?:connect|meet)|calendar)\b/i;
  if (introduction.test(body) && scheduling.test(body)) {
    return { decision: "routine-correspondence", reason: "Introduction/scheduling reply with no material investment evidence or attachment." };
  }
  return analyze;
}

function createBvIntelligenceAgent({ intakeService }) {
  if (!intakeService || ["checkForNewEmails", "previewEmails", "reanalyzeMessage"].some(key => typeof intakeService[key] !== "function")) {
    throw new TypeError("BV Intelligence requires the existing scoped intake service.");
  }
  // The agent owns routing and delegates to the same scoped intake pipeline.
  // It cannot approve proposals, write portfolio facts or expand mailbox access.
  return Object.freeze({
    runIntake: options => intakeService.checkForNewEmails(options),
    previewIntake: options => intakeService.previewEmails(options),
    reanalyzeSource: options => intakeService.reanalyzeMessage(options),
    recoverSkippedSource: async ({ user, graphMessageId, onProgress = () => {} }) => {
      onProgress({ phase: "processing", totalMessages: 1, completedMessages: 0 });
      const result = await intakeService.reanalyzeMessage({ user, graphMessageId, recoverSkipped: true });
      const processed = result.status === "processed" ? 1 : 0;
      return { checked: 1, processed, skipped: processed ? 0 : 1, failed: 0, proposalsCreated: result.proposalsCreated || 0, results: [{ ...result, kind: "message" }] };
    }
  });
}

module.exports = { evaluateEmailRelevance, createBvIntelligenceAgent };
