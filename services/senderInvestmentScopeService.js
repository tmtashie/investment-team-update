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

// Use a full, explicit investor-of-record field. A greeting, recipient,
// signature, filename or mention of an entity is not investor evidence.
const INVESTOR_FIELD = /^[^\S\r\n]*(?:investor(?:[ \t]+(?:entity|of[ \t]+record))?|limited[ \t]+partner(?:[ \t]+of[ \t]+record)?|(?:shareholder|holder)[ \t]+of[ \t]+record)[ \t]*:[ \t]*(.*)$/i;
const identityKey = value => typeof value === "string" ? value.trim().replace(/\s+/g, " ").toLowerCase() : "";

function distinguishSameIssuer(candidates, investments, directEvidence) {
  if (!Array.isArray(directEvidence) || directEvidence.length > 2) return null;
  const holdings = candidates.map(candidate => candidate.investment);
  // Do not use policy, entity text, or scoring to hide a restricted holding,
  // a second issuer, or two records for the same investor entity.
  if (holdings.some(holding => !investments.includes(holding))) return null;
  const issuer = identityKey(holdings[0].company);
  if (!issuer || holdings.some(holding => identityKey(holding.company) !== issuer)) return null;
  const entities = new Map(holdings.map(holding => [identityKey(holding.entity), holding]));
  if (entities.has("") || entities.size !== holdings.length) return null;

  const namedEntities = new Set();
  let corroborated = false;
  for (const text of directEvidence) {
    if (!text) continue;
    if (typeof text !== "string" || text.length > 60000) return null;
    const lines = text.split(/\r\n?|\n|\u2028|\u2029/);
    const remaining = [];
    let hasInvestorField = false;
    for (const line of lines) {
      const field = line.match(INVESTOR_FIELD);
      if (!field) { remaining.push(line); continue; }
      const entity = identityKey(field[1]);
      if (!entities.has(entity)) return null;
      namedEntities.add(entity);
      hasInvestorField = true;
    }
    // The issuer and its investor must be corroborated within the same
    // body or PDF; do not assemble identity from separate sources.
    if (hasInvestorField && generateInvestmentMatchCandidates({
      source: { sourceText: identityText(remaining.join("\n")) }, investments: holdings
    }).explicitCandidates.length) corroborated = true;
  }
  return corroborated && namedEntities.size === 1 ? entities.get([...namedEntities][0]) : null;
}

function matchPolicyHolding({ source, investments, restrictedInvestments = [], allowedIds, directEvidence = [] }) {
  const match = generateInvestmentMatchCandidates({
    source: {
      sourceText: identityText(source.sourceText),
      subject: identityText(source.subject)
      // No envelope sender, quoted address, or filename-only evidence.
    },
    investments: [...investments, ...restrictedInvestments]
  });
  const candidates = match.explicitCandidates;
  const holding = candidates.length === 1 ? candidates[0].investment :
    candidates.length > 1 && allowedIds ? distinguishSameIssuer(candidates, investments, directEvidence) : null;
  if (!holding?.id || !investments.includes(holding) ||
      (allowedIds && !allowedIds.has(holding.id))) return null;
  return holding;
}

module.exports = { normalizeEmail, parseSenderInvestmentScopes, parseSharedAdvisorSenders, matchPolicyHolding };
