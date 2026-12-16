"use strict";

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
    let outcome;
    try {
      const result = await coordinator.run(() => poll({ user: c.user }));
      outcome = ["completed", "catching-up", "deferred", "locked", "error"].includes(result?.status) ? result.status : "error";
    } catch (error) {
      outcome = error?.statusCode === 409 ? "busy" : "error";
    }
    if (outcome !== "busy") onOutcome(outcome);
    return outcome;
  }
  return { status, tick };
}

module.exports = { createIntakeCoordinator, createInternalEmailMonitor, INTERVAL_MS };
