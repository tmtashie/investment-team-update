const SEMANTIC_ONLY_CONFIDENCE_CAP = 84;

function cleanString(value, maxLength = 2000) {
  return String(value || "").trim().slice(0, maxLength);
}

function normalizeMatchText(value, maxLength = 500) {
  return cleanString(value, maxLength)
    .normalize("NFKD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/\b(limited liability company|incorporated|corporation|company|partners|holdings)\b/g, " ")
    .replace(/\b(l\.?l\.?c\.?|inc\.?|corp\.?|co\.?|l\.?p\.?|llp|ltd\.?)\b/g, " ")
    .replace(/&/g, " and ")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function compactMatchText(value) {
  return normalizeMatchText(value).replace(/\s+/g, "");
}

function stripTrailingLegalDesignation(value) {
  return cleanString(value, 500).replace(
    /(?:,|\s)+(?:limited liability company|incorporated|corporation|l\.?l\.?c\.?|inc\.?|corp\.?|co\.?|l\.?p\.?|llp|ltd\.?)\s*$/i,
    ""
  );
}

function compactDomainAlias(value) {
  return stripTrailingLegalDesignation(value)
    .toLowerCase()
    .replace(/&/g, "and")
    .replace(/[^a-z0-9]+/g, "")
    .trim();
}

// Generic financial terms are not investment identities, even when a
// portfolio contains a row with that label (for example, cash balances).
const GENERIC_IDENTITIES = new Set([
  "cash", "cash equivalents", "cash balance", "cash reserves", "cash reserve",
  "investment", "investments", "company", "companies", "ventures", "holdings",
  "partners", "portfolio", "capital", "fund", "funds", "revenue", "debt",
  "credit", "equity", "assets", "securities", "stock", "stocks", "bond", "bonds"
]);

function literalIdentityText(value, maxLength = 500) {
  return cleanString(value, maxLength)
    .normalize("NFKD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/&/g, " and ")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function identityPhraseVariants(value) {
  const full = literalIdentityText(value);
  // Only actual trailing legal designations may be omitted. Meaningful
  // words such as Company, Ventures, Holdings and Partners are retained.
  const stripped = stripTrailingLegalDesignation(value);
  return [...new Set([full, literalIdentityText(stripped)])]
    .filter((phrase) => phrase.length >= 4 && !GENERIC_IDENTITIES.has(phrase));
}

function hasExplicitPhrase(sourceText, phrase, { corroboratedDomain = false } = {}) {
  const variants = identityPhraseVariants(phrase);
  if (!variants.length) return false;
  const normalizedSource = ` ${literalIdentityText(sourceText, 60000)} `;
  const sourceTokens = normalizedSource.trim().split(" ").filter(Boolean);
  for (const normalizedPhrase of variants) {
    if (normalizedSource.includes(` ${normalizedPhrase} `)) return true;
    const compactPhrase = normalizedPhrase.replace(/ /g, "");
    // Five-character spelling variants (e.g. X-Loop / Xloop) are safe only
    // when the sender domain independently corroborates this exact identity.
    // Keep the six-character threshold for uncorroborated compact matching.
    // Never promote compacted generic finance words into identity evidence.
    if (GENERIC_IDENTITIES.has(compactPhrase) ||
        compactPhrase.length < (corroboratedDomain ? 5 : 6)) continue;
    // Preserve punctuation-normalized aliases without dropping significant
    // words from the source or matching inside another complete token.
    for (let start = 0; start < sourceTokens.length; start += 1) {
      let compactSpan = "";
      for (let end = start; end < sourceTokens.length && compactSpan.length < compactPhrase.length; end += 1) {
        compactSpan += sourceTokens[end];
        if (compactSpan === compactPhrase) return true;
      }
    }
  }
  return false;
}

function uniqueValues(values) {
  return Array.from(new Set(values.map((value) => cleanString(value, 200)).filter(Boolean)));
}

function getInvestmentAliasValues(investment) {
  const aliases = [
    investment && investment.company,
    investment && investment.legalName,
    investment && investment.fundName,
    investment && investment.investmentName,
    investment && investment.companyKey
  ].concat(Array.isArray(investment && investment.aliases) ? investment.aliases : [])
    .concat(Array.isArray(investment && investment.investmentAliases) ? investment.investmentAliases : []);
  const bareCompany = cleanString(investment?.company, 200).replace(/^STAGING TEST\s*[-:–—]\s*/i, "");
  return uniqueValues([...aliases, bareCompany]);
}

function getRootDomain(sender) {
  const emailOrDomain = cleanString(sender, 240).toLowerCase();
  const domain = (emailOrDomain.match(/@([^>\s]+)/) || [])[1] || emailOrDomain;
  const cleanDomain = domain.replace(/^https?:\/\//, "").replace(/^www\./, "").split(/[/?#]/)[0];
  const parts = cleanDomain.split(".").filter(Boolean);
  return parts.length >= 2 ? parts.slice(-2, -1)[0] || "" : "";
}

function getSenderDomain(sender) {
  const emailOrDomain = cleanString(sender, 240).toLowerCase();
  const domain = (emailOrDomain.match(/@([^>\s]+)/) || [])[1] || emailOrDomain;
  return domain.replace(/^https?:\/\//, "").replace(/^www\./, "").split(/[/?#]/)[0];
}

function normalizeDomainList(value) {
  const values = Array.isArray(value) ? value : cleanString(value, 4000).split(",");
  return uniqueValues(values.map((item) => getSenderDomain(item)).filter(Boolean));
}

function isHouseDomain(sender, houseDomains = []) {
  const senderDomain = getSenderDomain(sender);
  return Boolean(senderDomain && normalizeDomainList(houseDomains).some(
    (domain) => senderDomain === domain || senderDomain.endsWith(`.${domain}`)
  ));
}

function findMatchedAlias(sourceParts, aliases, configuredAliases, domainEvidence) {
  const sources = [
    ["source body", sourceParts.body, 100],
    ["subject", sourceParts.subject, 92],
    ["filename", sourceParts.filename, 72]
  ];
  for (const [location, source, weight] of sources) {
    for (const alias of aliases) {
      // Short acronyms require an explicitly configured alias and a case-sensitive token.
      const acronym = /^[A-Z][A-Z0-9]{2}$/.test(alias) && configuredAliases.includes(alias);
      const matches = acronym
        ? new RegExp(`(?<![A-Za-z0-9])${alias}(?![A-Za-z0-9])`).test(source)
        : hasExplicitPhrase(source, alias, {
            corroboratedDomain: Boolean(domainEvidence &&
              compactDomainAlias(alias) === compactDomainAlias(domainEvidence.alias))
          });
      if (matches) return { alias, location, weight };
    }
  }
  return null;
}

function scoreDomainEvidence(sender, aliases, houseDomains) {
  if (isHouseDomain(sender, houseDomains)) return null;
  const rootDomain = getRootDomain(sender);
  if (!rootDomain || rootDomain.length < 4) return null;
  const matchedAlias = aliases.find((alias) => {
    const compactAlias = compactDomainAlias(alias);
    return compactAlias.length >= 4 && compactAlias === compactDomainAlias(rootDomain);
  });
  return matchedAlias
    ? { alias: matchedAlias, domain: rootDomain, weight: 18, reason: `Sender domain '${rootDomain}' supports '${matchedAlias}'.` }
    : null;
}

function generateInvestmentMatchCandidates({ source, investments = [], houseDomains = [] }) {
  const sourceParts = {
    body: cleanString(source && source.sourceText, 60000),
    subject: cleanString(source && (source.matchSubject ?? source.subject), 240),
    sender: cleanString(source && source.sender, 240),
    filename: cleanString(source && source.filename, 240)
  };
  const candidates = investments.map((investment) => {
    const aliases = getInvestmentAliasValues(investment);
    const configuredAliases = [].concat(investment?.investmentAliases || [], investment?.aliases || []);
    const domainEvidence = scoreDomainEvidence(sourceParts.sender, aliases, houseDomains);
    const aliasMatch = findMatchedAlias(sourceParts, aliases, configuredAliases, domainEvidence);
    const score = (aliasMatch ? aliasMatch.weight : 0) + (domainEvidence ? domainEvidence.weight : 0);
    const evidence = [];
    if (aliasMatch) evidence.push(`Exact ${aliasMatch.location} match for '${aliasMatch.alias}'.`);
    if (domainEvidence) evidence.push(domainEvidence.reason);
    const evidenceTypes = [];
    if (aliasMatch) {
      evidenceTypes.push(
        aliasMatch.location === "source body"
          ? "sourceBody"
          : aliasMatch.location === "subject"
            ? "subject"
            : "attachmentFilename"
      );
    }
    if (domainEvidence) evidenceTypes.push("senderDomain");
    return {
      investment,
      investmentId: cleanString(investment && investment.id, 200),
      investmentName: cleanString(investment && investment.company, 200),
      entityName: cleanString(investment && investment.entity, 120),
      score,
      hasExplicitNameEvidence: Boolean(aliasMatch),
      hasDomainEvidence: Boolean(domainEvidence),
      evidenceTypes,
      matchedAlias: aliasMatch ? aliasMatch.alias : "",
      reason: evidence.join(" ")
    };
  }).filter((candidate) => candidate.score > 0)
    .sort((left, right) => right.score - left.score || left.investmentName.localeCompare(right.investmentName));
  const best = candidates[0] || null;
  const runnerUp = candidates[1] || null;
  const hasCompetingCandidate = Boolean(
    best && runnerUp && (runnerUp.hasExplicitNameEvidence || runnerUp.score >= best.score - 12)
  );
  return {
    candidates,
    explicitCandidates: candidates.filter((candidate) => candidate.hasExplicitNameEvidence),
    best,
    hasCompetingCandidate,
    status: hasCompetingCandidate
      ? "ambiguous"
      : best && best.hasExplicitNameEvidence
        ? "existing-confident"
        : best
          ? "existing-possible"
          : "no-match"
  };
}

function confidenceFromDeterministicCandidate(candidate, hasCompetingCandidate) {
  if (!candidate) return 0;
  if (candidate.hasExplicitNameEvidence && /filename/i.test(candidate.reason || "")) {
    return hasCompetingCandidate ? 72 : candidate.hasDomainEvidence ? 84 : 78;
  }
  if (candidate.hasExplicitNameEvidence && !hasCompetingCandidate) return candidate.hasDomainEvidence ? 98 : 96;
  if (candidate.hasExplicitNameEvidence) return 88;
  if (candidate.hasDomainEvidence && !hasCompetingCandidate) return 78;
  return 62;
}

module.exports = {
  SEMANTIC_ONLY_CONFIDENCE_CAP,
  compactMatchText,
  confidenceFromDeterministicCandidate,
  generateInvestmentMatchCandidates,
  getInvestmentAliasValues,
  getRootDomain,
  getSenderDomain,
  hasExplicitPhrase,
  isHouseDomain,
  normalizeDomainList,
  normalizeMatchText
};


