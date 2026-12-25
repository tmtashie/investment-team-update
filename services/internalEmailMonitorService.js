"use strict";

const { safeFailureStage } = require("./aiEmailPollingService");

// Single-process coordination between manual checks, exact-source recovery,
// reanalysis and the existing durable scheduled poller. The poller's disk
// lease and message-level reservations still protect restarts.
function createIntakeCoordinator() {
  let owner = null;
  function acquire() {
    if (owner) return null;
    const token = Symbol("intake");
    owner = token;
    return () => { if (owner === token) owner = null; };
  }
  async function run(operation) {
    const release = acquire();
    if (!release) throw Object.assign(new Error("Another investment email intake is running. Try again after it completes."), { statusCode: 409 });
    try { return await operation(); } finally { release(); }
  }
  return { acquire, run, isBusy: () => Boolean(owner) };
}

const INTERVAL_MS = 15 * 60 * 1000;
const COUNT_KEYS = ["checked", "processed", "skipped", "failed", "proposalsCreated"];
function safeCounts(value) {
  return Object.fromEntries(COUNT_KEYS.map(key => [key,
    Number.isSafeInteger(value?.[key]) && value[key] >= 0 ? value[key] : null]));
}
function safeScopeCount(value) {
  return Number.isSafeInteger(value) && value >= 0 ? value : null;
}
function safeTime(value) {
  if (typeof value !== "string" || !value || !Number.isFinite(Date.parse(value))) return "";
  return new Date(value).toISOString();
}
function summarizeMonitorHealth(polling, internal) {
  const state = polling?.state || {};
  const status = ["idle", "running", "catching-up", "error"].includes(state.status) ? state.status : "unknown";
  return {
    enabled: internal?.enabled === true,
    configured: internal?.configured === true,
    intervalMinutes: 15,
    configuredSenderCount: safeScopeCount(polling?.config?.configuredSenderCount),
    lastFinishedSenderCount: state.lastCompletedAt ? safeScopeCount(state.lastFinishedSenderCount) : null,
    status,
    lastAttemptAt: safeTime(state.lastAttemptAt),
    lastCompletedAt: safeTime(state.lastCompletedAt),
    checkpointAt: safeTime(state.checkpointAt),
    lastSuccessAt: safeTime(state.lastSuccessAt),
    nextRetryAt: safeTime(state.nextRetryAt),
    lastFailureAt: safeTime(state.lastFailureAt),
    lastFailureStage: safeFailureStage(state.lastFailureStage),
    counts: state.lastCompletedAt ? safeCounts(state.lastResult) : safeCounts(),
    backlogRemaining: state.backlogRemaining === true,
    lockActive: polling?.lock?.active === true
  };
}
function monitorRunLog(outcome, result) {
  const safeOutcome = ["completed", "catching-up", "deferred", "locked", "error"].includes(outcome) ? outcome : "unknown";
  return { outcome: safeOutcome, counts: safeCounts(result?.counts),
    senderScopeCount: ["completed", "catching-up", "error"].includes(safeOutcome) ? safeScopeCount(result?.senderScopeCount) : null,
    pages: Number.isSafeInteger(result?.pagesProcessed) && result.pagesProcessed >= 0 ? result.pagesProcessed : null,
    backlogRemaining: result?.backlogRemaining === true,
    ...(safeOutcome === "error" ? {
      failureStage: safeFailureStage(result?.failureStage) || "poller",
      failedAt: safeTime(result?.failedAt),
      nextRetryAt: safeTime(result?.nextRetryAt)
    } : {}) };
}

function createInternalEmailMonitor({ config, coordinator, poll, onOutcome = () => {} }) {
  function current() {
    const c = config();
    const configured = Boolean(c.autoEnabled === true && c.intakeEnabled === true &&
      c.graphConfigured === true && c.allowedSendersConfigured === true &&
      c.user?.role === "master-editor" && c.user?.email);
    return { enabled: c.enabled === true, configured, user: c.user };
  }
  function status() {
    const { enabled, configured } = current();
    return { enabled, configured, intervalMinutes: 15 };
  }
  async function tick() {
    const c = current();
    if (!c.enabled || !c.configured) return "disabled";
    if (coordinator.isBusy()) return "busy";
    let outcome, result;
    try {
      result = await coordinator.run(() => poll({ user: c.user }));
      outcome = ["completed", "catching-up", "deferred", "locked", "error"].includes(result?.status) ? result.status : "error";
    } catch (error) {
      outcome = error?.statusCode === 409 ? "busy" : "error";
    }
    if (outcome !== "busy") onOutcome(outcome, monitorRunLog(outcome, result));
    return outcome;
  }
  return { status, tick };
}

module.exports = { createIntakeCoordinator, createInternalEmailMonitor, INTERVAL_MS, summarizeMonitorHealth, monitorRunLog };
