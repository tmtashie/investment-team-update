const { reportCalendarDate } = require("../public/aiUpdateSafety");

const definitions = [
  ["revenue", "Revenue", /^(?:(?:quarterly|monthly|annual|net|gross|sales) )?revenue$/],
  ["mrr", "Monthly recurring revenue", /^(mrr|monthly recurring revenue)$/],
  ["arr", "Annual recurring revenue", /^(arr|annual recurring revenue)$/],
  ["cash", "Cash balance", /^(cash|cash balance|cash on hand|cash and cash equivalents)$/],
  ["monthlyBurn", "Monthly cash burn", /^(monthly (?:net |cash )?burn(?: rate)?|(?:net |cash )?burn(?: rate)? per month)$/],
  ["runway", "Cash runway", /^(cash )?runway$/],
  ["estimatedValuation", "Management estimated valuation", /^(?:management |company |investor |new )*(?:estimat(?:ed|e) (?:valuation|value)|estimated (?:stake|position) value|management valuation)$/],
  ["officialValue", "Official valuation", /^official (?:valuation|value)$/],
  ["internalValue", "Internal valuation", /^internal (?:valuation|value)$/],
  ["invested", "Invested capital", /^(?:invested (?:amount|capital)|amount invested|capital invested|investment cost)$/],
  ["expectedMoic", "Expected MOIC", /^(?:expected|projected|target|forecast) moic$/],
  ["newCustomers", "New customers", /^(?:new (?:enterprise )?customers?(?: added)?|(?:enterprise )?customer additions)$/]
];

function text(value, limit = 2000) {
  return typeof value === "string" || typeof value === "number" ? String(value).trim().slice(0, limit) : "";
}

function words(value) {
  return text(value).replace(/([a-z])([A-Z])/g, "$1 $2").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

function metricDefinition(field, evidence = "", factType = "") {
  const name = words(field);
  const quote = words(evidence);
  const kind = words(factType);
  if (/(?:valuation|(?:stake|position|investment) value)/.test(name) &&
      !/^(?:official|internal) /.test(name) &&
      /\b(?:estimat\w*|project\w*|indicative)\b/.test(`${name} ${quote} ${kind}`)) {
    return ["estimatedValuation", "Management estimated valuation"];
  }
  if (/^(?:official|internal) (?:valuation|value)$/.test(name) &&
      /\b(?:management|issuer)\b.{0,40}\b(?:estimat\w*|project\w*)\b/.test(quote)) {
    return ["estimatedValuation", "Management estimated valuation"];
  }
  if (/^(?:net |cash )?burn(?: rate)?$/.test(name) && /\b(monthly|per month|each month)\b/.test(quote)) {
    return ["monthlyBurn", "Monthly cash burn"];
  }
  if (name === "moic" && /\b(expected|projected|target|forecast)\b/.test(`${kind} ${quote}`)) {
    return ["expectedMoic", "Expected MOIC"];
  }
  return definitions.find((definition) => definition[2].test(name)) || [name, text(field)];
}

const AMOUNT = "(?:USD|CAD|AUD|EUR|GBP|CHF|JPY|US\\$|CA\\$|A\\$|[$€£])?\\s*[+-]?\\d+(?:,\\d{3})*(?:\\.\\d+)?\\s*(?:billion|million|thousand|bn|mm|[kmb])?(?:\\s*(?:USD|CAD|AUD|EUR|GBP|CHF|JPY|%|x|×))?";
const MOVEMENT = new RegExp(`\\bfrom\\s+(${AMOUNT})\\s+to\\s+(${AMOUNT})(?![\\w,])`, "gi");

function parseMeasure(value, suppliedUnit = "") {
  const raw = text(value, 100).replace(/\u2212/g, "-").replace(/^\(([\s\S]+)\)$/, "-$1");
  const match = raw.match(/^([+-])?\s*(USD|CAD|AUD|EUR|GBP|CHF|JPY|US\$|CA\$|A\$|[$€£])?\s*([+-])?\s*(\d+(?:,\d{3})*(?:\.\d+)?)\s*(billion|million|thousand|bn|mm|[kmb])?\s*(USD|CAD|AUD|EUR|GBP|CHF|JPY|%|x|×)?$/i);
  if (!match || (match[1] && match[3])) return null;
  const scales = { k: 1e3, thousand: 1e3, m: 1e6, mm: 1e6, million: 1e6, b: 1e9, bn: 1e9, billion: 1e9 };
  const currency = { "$": "USD", "US$": "USD", "CA$": "CAD", "A$": "AUD", "€": "EUR", "£": "GBP" };
  const normalizeUnit = (unit) => {
    const normalized = text(unit).toUpperCase();
    if (/^(?:X|×|MULTIPLE|TURN[S]?)$/.test(normalized)) return "X";
    const rateUnit = normalized.match(/^(USD|CAD|AUD|EUR|GBP|CHF|JPY)(?:\s*\/\s*(?:MONTH|MO)|\s+PER MONTH)$/);
    if (rateUnit) return rateUnit[1];
    if (/^(?:PERCENT|%)$/.test(normalized)) return "%";
    if (/^(?:CUSTOMERS?|COUNT|UNITS?)$/.test(normalized)) return "COUNT";
    return currency[normalized] || normalized;
  };
  const leadingUnit = normalizeUnit(match[2]);
  const trailingUnit = normalizeUnit(match[6]);
  const declaredUnit = normalizeUnit(suppliedUnit);
  // A bare dollar sign can be qualified by a source currency such as CAD.
  const unit = trailingUnit || (match[2] === "$" && declaredUnit ? declaredUnit : leadingUnit) || declaredUnit;
  if (leadingUnit && trailingUnit && leadingUnit !== trailingUnit && match[2] !== "$") return null;
  if (declaredUnit && unit !== declaredUnit) return null;
  const number = Number(match[4].replace(/,/g, "")) * (scales[(match[5] || "").toLowerCase()] || 1) *
    ((match[1] || match[3]) === "-" ? -1 : 1);
  return Number.isFinite(number) ? { number, unit } : null;
}

function compatibleUnits(left, right) {
  return left && right && (!left.unit || !right.unit || left.unit === right.unit);
}

function periodBasis(period, field) {
  const key = metricDefinition(field)[0];
  if (key === "mrr") return "month";
  if (key === "arr") return "year";
  const context = words(`${period} ${field}`);
  if (/\b(?:q[1-4]|quarter(?:ly)?)\b/.test(context)) return "quarter";
  if (/\b(?:fy|fy\d+|annual|year(?:ly)?)\b/.test(context)) return "year";
  if (/\b(?:monthly|january|february|march|april|may|june|july|august|september|october|november|december)\b/.test(context)) return "month";
  return "";
}

function normalizedMetric(item, value) {
  const field = text(item.field || item.actionType, 160);
  const sourceEvidence = text(item.sourceEvidence);
  const [key, label] = metricDefinition(field, sourceEvidence, item.factType);
  const rawValue = text(value, 500);
  if (!field || !rawValue || !sourceEvidence || item.evidenceStatus !== "verified") return null;
  const factType = text(item.factType, 120);
  const basis = periodBasis(item.period, field);
  const role = /\b(prior|previous|comparative)\b/i.test(factType)
    ? "prior" : key === "estimatedValuation" || key === "expectedMoic" ||
      /\b(forecast|projected|target|budget|estimate|run.rate)\b/i.test(factType) ? "estimate" : "reported";
  const unit = text(item.unit, 80) || (key === "expectedMoic" ? "x" : key === "newCustomers" ? "count" : "");
  const metric = {
    key, label, field, value: rawValue, unit, role, basis, factType,
    period: text(item.period, 120), date: reportCalendarDate(item.date), sourceEvidence,
    sourcePage: text(item.sourcePage, 40), confidence: Number(item.confidence) || 0
  };
  const movements = quotedMovements(metric);
  if (movements.some(({ before, after }) => matchesMeasure(metric, before) && !matchesMeasure(metric, after))) {
    metric.role = "prior";
  }
  return metric;
}

function quotedMovements(metric) {
  // Compare amounts within the same cited sentence as the metric.
  return metric.sourceEvidence.split(/(?<=[.!?])\s+|\n+/).flatMap((evidence) => {
    const normalized = words(evidence);
    const names = [metric.field, metric.label, metric.key].map(words);
    if (!names.some((name) => name && ` ${normalized} `.includes(` ${name} `))) return [];
    if (metric.key === "revenue" && /\b(?:monthly|annual) recurring revenue\b/.test(normalized)) return [];
    return Array.from(evidence.matchAll(MOVEMENT), (match) => ({
      before: match[1].trim(), after: match[2].trim(), evidence
    }));
  });
}

function matchesMeasure(metric, value) {
  const reported = parseMeasure(metric.value, metric.unit);
  const cited = parseMeasure(value, metric.unit);
  return compatibleUnits(reported, cited) && reported.number === cited.number;
}

function previousFromQuote(metric) {
  const matches = quotedMovements(metric).filter(({ after }) => matchesMeasure(metric, after));
  if (matches.length !== 1) return null;
  const { before, evidence } = matches[0];
  const prior = parseMeasure(before, metric.unit);
  if (!compatibleUnits(prior, parseMeasure(metric.value, metric.unit))) return null;
  return { value: before, unit: prior.unit, sourceEvidence: evidence };
}

function reportOrder(row) {
  const original = text(row.aiSourceDate, 80);
  const date = reportCalendarDate(original || row.date);
  if (!date) return "";
  const instant = /T/.test(original) ? Date.parse(original) : NaN;
  return date + (Number.isFinite(instant) ? "|" + new Date(instant).toISOString() : "");
}

function previousReportedMetric(metric, priorReports, reportDate, sourceDate) {
  const order = reportOrder({ date: reportDate, aiSourceDate: sourceDate });
  if (!order || !["reported", "estimate"].includes(metric.role)) return null;
  for (const report of priorReports.slice().sort((left, right) => reportOrder(right).localeCompare(reportOrder(left)))) {
    const priorOrder = reportOrder(report);
    if (!priorOrder || priorOrder >= order ||
        (reportCalendarDate(report.aiSourceDate || report.date) === reportDate &&
          (!priorOrder.includes("|") || !order.includes("|")))) continue;
    const candidates = (report.aiMetrics || []).filter((item) =>
      item.key === metric.key && item.role === metric.role &&
      item.basis === (metric.basis ?? periodBasis(metric.period, metric.field)) &&
      (!item.period || !metric.period || words(item.period) !== words(metric.period)) &&
      (!item.date || !metric.date || item.date < metric.date) &&
      compatibleUnits(parseMeasure(item.value, item.unit), parseMeasure(metric.value, metric.unit))
    );
    const values = new Set(candidates.map((item) => parseMeasure(item.value, item.unit).number));
    if (values.size > 1) return null;
    if (candidates.length) {
      return { ...candidates[0], reportDate: reportCalendarDate(report.aiSourceDate || report.date) };
    }
  }
  return null;
}

function previousFactInSource(metric, metrics) {
  const current = parseMeasure(metric.value, metric.unit);
  const candidates = metrics.filter((item) =>
    item.key === metric.key && item.role === "prior" && item.basis === metric.basis &&
    (!item.period || !metric.period || words(item.period) !== words(metric.period)) &&
    (!item.date || !metric.date || item.date < metric.date) &&
    compatibleUnits(parseMeasure(item.value, item.unit), current)
  );
  if (new Set(candidates.map((item) => parseMeasure(item.value, item.unit).number)).size !== 1) return null;
  return candidates[0];
}

function buildInvestorReportMetrics(proposal, investment, reportDate) {
  const extractedData = proposal.extractedData || {};
  const facts = Array.isArray(extractedData.facts) ? extractedData.facts : [];
  const changes = Array.isArray(proposal.proposedChanges) ? proposal.proposedChanges : [];
  const metrics = [];
  for (const [items, selectValue] of [[facts, (item) => item.value], [changes, (item) => item.proposedValue]]) {
    for (const item of items) {
      if (!item) continue;
      const metric = normalizedMetric(item, selectValue(item));
      if (!metric) continue;
      const duplicate = metrics.some((existing) => {
        const left = parseMeasure(existing.value, existing.unit);
        const right = parseMeasure(metric.value, metric.unit);
        return existing.key === metric.key && existing.period === metric.period && existing.date === metric.date &&
          existing.sourcePage === metric.sourcePage && existing.sourceEvidence === metric.sourceEvidence &&
          (existing.value === metric.value || (compatibleUnits(left, right) && left.number === right.number));
      });
      if (!duplicate) metrics.push(metric);
    }
  }

  const priorReports = Array.isArray(investment.reportUpdates) ? investment.reportUpdates : [];
  for (const metric of metrics) {
    if (metric.role === "prior") continue;
    const prior = previousFromQuote(metric) || previousFactInSource(metric, metrics) ||
      previousReportedMetric(metric, priorReports, reportDate, proposal.sourceDate);
    if (!prior) continue;
    metric.previousValue = prior.value;
    metric.previousUnit = prior.unit;
    metric.previousEvidence = prior.sourceEvidence;
    metric.previousReportDate = prior.reportDate || "";
    const before = parseMeasure(prior.value, prior.unit);
    const after = parseMeasure(metric.value, metric.unit);
    if (compatibleUnits(before, after) && before.number > 0) {
      metric.changePercent = Number(((after.number - before.number) / before.number * 100).toFixed(2));
    }
  }
  return metrics;
}

function uniqueCurrentMetric(metrics, key) {
  const candidates = metrics.filter((metric) => metric.key === key && metric.role !== "prior");
  if (!candidates.length) return null;
  const first = candidates[0];
  const measure = parseMeasure(first.value, first.unit);
  if (!measure || candidates.some((item) => {
    const other = parseMeasure(item.value, item.unit);
    return !compatibleUnits(measure, other) || other.number !== measure.number ||
      item.period !== first.period || item.date !== first.date || item.role !== first.role;
  })) return null;
  return { ...first, measure };
}

function appendCalculatedRunway(metrics) {
  const cash = uniqueCurrentMetric(metrics, "cash");
  const burn = uniqueCurrentMetric(metrics, "monthlyBurn");
  if (!cash || !burn || cash.role !== "reported" || burn.role !== "reported" ||
      !compatibleUnits(cash.measure, burn.measure) ||
      (cash.period && burn.period && words(cash.period) !== words(burn.period)) ||
      (cash.date && burn.date && cash.date !== burn.date) ||
      cash.measure.number < 0 || burn.measure.number <= 0) return;
  metrics.push({
    key: "calculatedRunway", label: "Calculated cash runway",
    value: String(Number((cash.measure.number / burn.measure.number).toFixed(2))),
    unit: "months", role: "calculated", period: cash.period || burn.period,
    sourceEvidence: `Cash: ${cash.sourceEvidence}\nMonthly burn: ${burn.sourceEvidence}`
  });
}

function expectedMoicFromMetrics(metrics, investment) {
  const explicit = uniqueCurrentMetric(metrics, "expectedMoic");
  if (metrics.some((metric) => metric.key === "expectedMoic" && metric.role !== "prior")) {
    return explicit && explicit.measure.number >= 0 ? explicit.measure.number : null;
  }
  const estimate = uniqueCurrentMetric(metrics, "estimatedValuation");
  // A company-wide valuation cannot be divided by the cost of one investor's stake.
  if (!estimate || !/\b(?:(?:your|our|beaman(?: ventures)?(?: s)?) (?:investment|stake|holding|position)|(?:our|your) shares)\b/i.test(words(estimate.sourceEvidence))) return null;
  const invested = parseMeasure(investment.amount, investment.currency);
  const distributions = parseMeasure(investment.distributionAmount, investment.currency);
  if (!compatibleUnits(estimate.measure, invested) || estimate.measure.number < 0 || invested.number <= 0 ||
      distributions?.number || (investment.capitalActivity || []).length) return null;
  return Number((estimate.measure.number / invested.number).toFixed(4));
}

module.exports = { appendCalculatedRunway, buildInvestorReportMetrics, expectedMoicFromMetrics, metricDefinition, previousReportedMetric };
