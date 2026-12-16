"use strict";

// Initial deterministic relevance gate. Ambiguous messages, forwarded threads,
// attachments and evidence of material change go through the full analysis path.
// Outlook/secure gateways can wrap reply headers and render ordinary website links
// as very long redirect URLs. Normalize only for this narrow relevance gate;
// full analysis and the retained source keep their original evidence.
function introductionGateBody(bodyText) {
  let text = String(bodyText || "");
  // Trim a marked reply only when the quoted block has no unquoted addendum.
  const quote = /\n[ \t]*On [^\n]{1,240}(?:\n[^\n]{1,240}){0,2}?\s+wrote:[ \t]*(?=\n[ \t]*\n?[ \t]*>)/i.exec(text);
  if (quote) {
    const tail = text.slice(quote.index + quote[0].length)
      .split(/\n[ \t]*\\?--[ \t]*(?:\n|$)/)[0];
    if (tail.split("\n").every(line => !line.trim() || /^\s*>/.test(line))) {
      text = text.slice(0, quote.index);
    }
  }
  return text
    // Only visibly generic profile/website labels on a known mail-security
    // wrapper are omitted from the length check. Financing/deck links remain.
    .replace(/\[((?:(?:robotics|technology|software)\s+)?company|(?:our\s+)?website|nonprofit|non-profit|linkedin)\s*\]\(https:\/\/urldefense\.proofpoint\.com\/v2\/url\?[^\s)]*(?:\n[^\s)]*)*\)/gi, "$1")
    .trim();
}

function evaluateEmailRelevance({ message = {}, bodyText = "" } = {}) {
  const subject = String(message.subject || "").trim();
  const body = introductionGateBody(bodyText);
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
  if (introduction.test(body) && (scheduling.test(body) || /\b(?:great|nice|pleased|excited|looking forward)\s+to\s+(?:connect|meet|learn|speak|chat|talk)\b/i.test(body))) {
    return { decision: "routine-correspondence", reason: "Introduction/scheduling reply with no material investment evidence or attachment." };
  }
  return analyze;
}

// Narrow routing gate, not a finding or approval. A uniquely matched issuer's
// financing correspondence still needs the existing source-evidence analyzer.
function isFinanceReviewCandidate(source = {}) {
  if (source.hasAttachments || source.filename ||
      ["attachments", "pdfAttachments", "unresolvedAttachments", "skippedAttachments"].some(key => Array.isArray(source[key]) && source[key].length)) return false;
  const subject = String(source.subject || "").trim();
  if (/\b(?:fw|fwd|forwarded):/i.test(subject)) return false;
  if (!/^(?:re:\s*)*(?:accountant|accounting|extension agreement|loan extension|credit facility|line of credit|loc|debt update|financing update|loan update)(?:\s*[-:–—]\s*[^\n]{1,80})?$/i.test(subject)) return false;
  const body = String(source.emailBodyText || "").trim();
  if (!body || body.length > 12000 || /\b(?:forwarded message|original message)\b|^\s*(?:from|sent):/im.test(body)) return false;
  // Never shortcut a source that might introduce another investment.
  if (/\b(?:new (?:deal|investment|opportunit\w*|venture)|invest(?:ing|ment)? in|third[- ]party|another company|co[- ]investment|pitch deck|multiple opportunities)\b/i.test(body)) return false;
  // This weaker signal is only a second-pass analysis candidate. It cannot
  // establish a fact, a change, a match, or a proposal by itself.
  return /\b(?:line of credit|credit line|credit facility|loc|loan|promissory note|convertible note|outstanding debt|note maturity|extension agreement)\b/i.test(body);
}

function isMaterialPortfolioCorrespondence(source = {}) {
  if (!isFinanceReviewCandidate(source)) return false;
  const body = String(source.emailBodyText || "").trim();
  if (/\bintroduc\w*\b/i.test(body)) return false;
  const finance = /\b(?:line of credit|loc|credit (?:line|facility)|(?:bridge |term |senior |secured )?loan|promissory note|outstanding debt|note maturity)\b/i;
  const event = /\b(?:extend(?:ed|ing)?|extension|renew(?:ed|al|ing)?|matur(?:e[ds]?|ity|ing)|due|expir(?:e[ds]?|ation|ing)|draw(?:n|ing)?|drawdown|now outstanding|increas\w*|reduc\w*|repay\w*|repaid|payment|interest rate|paid|funded|approved|signed|executed|amend\w*|default\w*|covenant\w*)\b|\$\s*\d|\b\d+(?:\.\d+)?\s*%/i;
  const sentences = body.split(/(?<=[.!?])\s+|\n+/).filter(Boolean);
  return sentences.some(sentence => finance.test(sentence) && event.test(sentence));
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
    previewHistorical: options => intakeService.previewHistoricalEmails(options),
    recoverHistorical: async ({user,candidate,onProgress=()=>{}}) => {
      onProgress({phase:"processing",totalMessages:1,completedMessages:0});
      const result=await intakeService.recoverHistoricalSource({user,candidate});
      const processed=result.status==="processed"?1:0;
      return {checked:1,processed,skipped:processed?0:1,failed:0,proposalsCreated:result.proposalsCreated||0,results:[{...result,kind:"message"}]};
    },
    reanalyzeSource: options => intakeService.reanalyzeMessage(options),
    recoverSkippedSource: async ({ user, graphMessageId, onProgress = () => {} }) => {
      onProgress({ phase: "processing", totalMessages: 1, completedMessages: 0 });
      const result = await intakeService.reanalyzeMessage({ user, graphMessageId, recoverSkipped: true });
      const processed = result.status === "processed" ? 1 : 0;
      return { checked: 1, processed, skipped: processed ? 0 : 1, failed: 0, proposalsCreated: result.proposalsCreated || 0, results: [{ ...result, kind: "message" }] };
    }
  });
}

module.exports = { evaluateEmailRelevance, isMaterialPortfolioCorrespondence, isFinanceReviewCandidate, createBvIntelligenceAgent };
