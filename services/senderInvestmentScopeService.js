"use strict";

const { generateInvestmentMatchCandidates } = require("./investmentMatchService");

const EMAIL = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;
const HOLDING_ID = /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,159}$/;
const normalizeEmail = value => String(value || "").trim().toLowerCase();

function parseSenderInvestmentScopes(value) {
  const raw = String(value || "").trim();
  if (!raw) return new Map();
  let parsed;
  try { parsed = JSON.parse(raw); } catch { throw new Error("AI_EMAIL_SENDER_INVESTMENT_SCOPES must be valid JSON."); }
  if (!parsed || Array.isArray(parsed) || typeof parsed !== "object") {
    throw new Error("AI_EMAIL_SENDER_INVESTMENT_SCOPES must be a JSON object.");
  }
  const rules = new Map();
  for (const [key, ids] of Object.entries(parsed)) {
    const sender = normalizeEmail(key);
    if (!EMAIL.test(sender) || rules.has(sender) || !Array.isArray(ids) || !ids.length ||
        ids.some(id => typeof id !== "string" || !HOLDING_ID.test(id))) {
      throw new Error("Each sender scope requires a unique exact email and an array of exact saved holding IDs.");
    }
    rules.set(sender, new Set(ids));
  }
  return rules;
}

function parseSharedAdvisorSenders(value) {
  const senders = String(value || "").split(",").map(normalizeEmail).filter(Boolean);
  if (senders.some(sender => !EMAIL.test(sender))) {
    throw new Error("AI_EMAIL_SHARED_ADVISOR_SENDERS must contain only exact email addresses.");
  }
  return new Set(senders);
}

// Remove address/domain strings before looking for independently named holdings.
function identityText(value) {
  return String(value || "").slice(0, 60000)
    .replace(/(?:https?:\/\/|www\.)\S+|[^\s@<>]+@[^\s@<>]+|\b[a-z0-9-]+(?:\.[a-z0-9-]+)*\.[a-z]{2,24}\b/gi, " ");
}

function matchPolicyHolding({ source, investments, restrictedInvestments = [], allowedIds }) {
  const match = generateInvestmentMatchCandidates({
    source: {
      sourceText: identityText(source.sourceText),
      subject: identityText(source.subject)
      // No envelope sender, quoted address, or filename-only evidence.
    },
    investments: [...investments, ...restrictedInvestments]
  });
  if (match.explicitCandidates.length !== 1) return null;
  const candidate = match.explicitCandidates[0];
  const holding = candidate.investment;
  if (!holding.id || !investments.includes(holding) ||
      (allowedIds && !allowedIds.has(holding.id))) return null;
  return holding;
}

module.exports = { normalizeEmail, parseSenderInvestmentScopes, parseSharedAdvisorSenders, matchPolicyHolding };
