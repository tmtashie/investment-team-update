"use strict";

function normalizeEmail(value) {
  return String(value || "").trim().toLowerCase();
}

function normalizeToken(value) {
  return String(value || "").toLowerCase().replace(/&/g, " and ").replace(/[^a-z0-9]+/g, " ").trim().replace(/\s+/g, " ");
}

function parseSenderInvestmentScopes(value) {
  const raw = String(value || "").trim();
  if (!raw) return new Map();
  let parsed;
  try { parsed = JSON.parse(raw); } catch { throw new Error("AI_EMAIL_SENDER_INVESTMENT_SCOPES must be valid JSON."); }
  if (!parsed || Array.isArray(parsed) || typeof parsed !== "object") throw new Error("AI_EMAIL_SENDER_INVESTMENT_SCOPES must be a JSON object.");
  const rules = new Map();
  for (const [senderRaw, scopesRaw] of Object.entries(parsed)) {
    const sender = normalizeEmail(senderRaw);
    const scopes = (Array.isArray(scopesRaw) ? scopesRaw : [scopesRaw]).map(normalizeToken).filter(Boolean);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(sender) || !scopes.length) throw new Error("Every sender scope rule requires a valid email and at least one investment name.");
    rules.set(sender, Array.from(new Set(scopes)));
  }
  return rules;
}

function investmentIdentityText(investment) {
  const aliases = Array.isArray(investment && investment.aliases) ? investment.aliases : [];
  return normalizeToken([investment && investment.company, investment && investment.name, investment && investment.fundName, investment && investment.opportunityName, ...aliases].filter(Boolean).join(" "));
}

function scopeInvestmentsForSender({ sender, investments = [], rules = new Map() }) {
  const normalizedSender = normalizeEmail(sender);
  const scopes = rules.get(normalizedSender);
  if (!scopes) return { configured: false, sender: normalizedSender, scopes: [], investments };
  const matched = investments.filter((investment) => {
    const identity = investmentIdentityText(investment);
    return scopes.some((scope) => identity === scope || identity.includes(scope) || scope.includes(identity));
  });
  return { configured: true, sender: normalizedSender, scopes: [...scopes], investments: matched };
}

module.exports = { normalizeToken, parseSenderInvestmentScopes, scopeInvestmentsForSender };
