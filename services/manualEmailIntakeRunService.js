const crypto = require("crypto");

const COUNTS = ["checked", "processed", "skipped", "failed", "proposalsCreated"];
function summary(value = {}) {
  const result = Object.fromEntries(COUNTS.map(key => [key, Number.isSafeInteger(value[key]) && value[key] >= 0 ? value[key] : 0]));
  for (const key of ["scannedMessages", "totalMessages", "completedMessages"]) {
    if (Number.isSafeInteger(value[key]) && value[key] >= 0) result[key] = value[key];
  }
  if (typeof value.scanLimitReached === "boolean") result.scanLimitReached = value.scanLimitReached;
  return result;
}

function createManualEmailIntakeRunService({ read, write, runCheck, now = () => new Date().toISOString(), makeId = () => crypto.randomUUID(), onError = () => {}, acquireIntake = () => () => {} }) {
  const records = new Map();
  const details = new Map();
  let active = null;
  let activeRequest = "";
  const saved = read();
  for (const entry of (Array.isArray(saved) ? saved : [])) {
    if (!entry || typeof entry.owner !== "string" || !entry.id) continue;
    if (entry.status === "running") {
      entry.status = "interrupted";
      entry.finishedAt = now();
      entry.error = "The server restarted before this run could report completion. Review staged proposals before starting another check.";
    }
    records.set(entry.owner, entry);
  }
  function persist() { write([...records.values()]); }
  // Persist interrupted status on startup, without restarting any intake.
  if (records.size) safePersist();
  function safePersist() { try { persist(); } catch (error) { onError(error); } }
  function ownerKey(user) { return String(user && user.email || "").trim().toLowerCase(); }
  function get(user) {
    const record = records.get(ownerKey(user));
    if (!record) return null;
    const { owner, ...run } = record;
    return { ...run, ...(details.has(owner) ? { result: details.get(owner) } : {}) };
  }
  function start(user, { recoveryGraphMessageId = "", historicalCandidate = null, historicalRequestKey = "" } = {}) {
    if (historicalCandidate && (recoveryGraphMessageId || !historicalRequestKey)) throw Object.assign(new Error("Invalid historical recovery."),{statusCode:400});
    const requestKey=historicalCandidate?"historical:"+historicalRequestKey:"legacy:"+recoveryGraphMessageId;
    const owner = ownerKey(user);
    if (!owner) throw Object.assign(new Error("Authenticated editor required."), { statusCode: 403 });
    if (active) {
      if (active.owner === owner && activeRequest === requestKey) return get(user);
      throw Object.assign(new Error("Another manual email intake is already running."), { statusCode: 409 });
    }
    const releaseIntake = acquireIntake();
    if (!releaseIntake) throw Object.assign(new Error("Another investment email intake is running. Try again after it completes."), { statusCode: 409 });
    const prior = records.get(owner);
    const record = { id: makeId(), owner, kind: recoveryGraphMessageId || historicalCandidate ? "recovery" : "inbox-check", status: "running", phase: "scanning", startedAt: now(), updatedAt: now(), progress: summary() };
    records.set(owner, record);
    try { persist(); } catch (error) {
      if (prior) records.set(owner, prior); else records.delete(owner);
      releaseIntake();
      throw error;
    }
    details.delete(owner);
    active = record;
    activeRequest = requestKey;
    // No HTTP request remains open while Graph and AI analysis run.
    Promise.resolve().then(async () => {
      try {
        const result = await runCheck({ user, recoveryGraphMessageId, ...(historicalCandidate?{historicalCandidate}:{}), onProgress: (progress) => {
          record.phase = progress.phase === "processing" ? "processing" : "scanning";
          record.progress = summary(progress);
          record.updatedAt = now();
          safePersist();
        } });
        record.status = result.error || result.configured === false ? "failed" : "completed";
        record.progress = { ...record.progress, ...summary(result) };
        if (record.status === "failed") record.error = "Microsoft 365 intake did not complete. Review the result before retrying.";
        details.set(owner, result);
      } catch (error) {
        record.status = "failed";
        record.error = "Microsoft 365 intake ended unexpectedly. Review staged proposals before retrying.";
        onError(error);
      } finally {
        record.phase = "finished";
        record.finishedAt = record.updatedAt = now();
        active = null;
        activeRequest = "";
        releaseIntake();
        safePersist();
      }
    });
    return get(user);
  }
  return { start, get };
}

module.exports = { createManualEmailIntakeRunService };
