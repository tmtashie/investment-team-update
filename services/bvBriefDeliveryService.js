const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const { reportCalendarDate } = require("../public/aiUpdateSafety");

class DeliveryError extends Error {
  constructor(statusCode, message) { super(message); this.statusCode = statusCode; }
}

function readRecord(file) {
  try {
    const record=JSON.parse(fs.readFileSync(file,"utf8"));
    if (!record || typeof record !== "object" || Array.isArray(record)) throw new Error("Invalid delivery record.");
    return record;
  }
  catch (error) { if (error.code === "ENOENT") return null; throw error; }
}

// Exclusive reservation before network I/O; leave it in place even when a
// request times out, the provider rejects, or the process restarts.
function writeExclusive(file, record) {
  const fd = fs.openSync(file,"wx",0o600);
  try {
    fs.writeFileSync(fd,JSON.stringify(record)+"\n","utf8");
    fs.fsyncSync(fd);
  } finally { fs.closeSync(fd); }
}

function createBvBriefDelivery({ directory, config, snapshot, send, now = () => new Date() }) {
  function context(user) {
    const settings = config();
    const email = String(user?.email || "").trim().toLowerCase();
    const recipient = String(settings.recipient || "").trim().toLowerCase();
    // No free-form recipient or shared-account configuration.
    const eligible = Boolean(settings.individualMaster && user?.role === "master-editor" &&
      email && email === recipient && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(recipient));
    const day = reportCalendarDate(now().toISOString());
    if (!day) throw new DeliveryError(503,"Delivery date unavailable.");
    return { day, eligible, recipient:eligible ? recipient : "", enabled:settings.enabled === true, mailConfigured:settings.mailConfigured === true };
  }
  function paths(day) {
    return {reservation:path.join(directory,day+".json"),receipt:path.join(directory,day+"-result.json")};
  }
  function status(day) {
    const files = paths(day);
    try {
      const reservation = readRecord(files.reservation);
      const receipt = readRecord(files.receipt);
      if (!reservation && !receipt) return "not-attempted";
      if (reservation && receipt?.status === "accepted" && receipt.fingerprint === reservation.fingerprint) return "accepted";
      return "reserved-or-uncertain";
    } catch { return "reserved-or-uncertain"; }
  }
  function preview(user) {
    const ctx = context(user);
    const deliveryStatus = status(ctx.day);
    const available = ctx.enabled && ctx.eligible && ctx.mailConfigured && deliveryStatus === "not-attempted";
    if (!ctx.eligible || !ctx.enabled || !ctx.mailConfigured) {
      return {day:ctx.day,enabled:ctx.enabled,configured:ctx.eligible && ctx.mailConfigured,available:false,deliveryStatus};
    }
    const data = snapshot(user);
    if (data.brief?.day !== ctx.day || !data.brief.ready || typeof data.text !== "string") throw new DeliveryError(503,"Complete current-day briefing unavailable.");
    const subject = "BV Intelligence — internal daily brief — "+ctx.day;
    const text = data.text.replace("No email has been sent. ","").replace("no reminder synchronization, email check, or delivery was triggered.","no reminder synchronization or email check was triggered.");
    const fingerprint = crypto.createHash("sha256").update(JSON.stringify([ctx.recipient,subject,text])).digest("hex");
    return {day:ctx.day,enabled:true,configured:true,available,deliveryStatus,recipient:ctx.recipient,subject,text,fingerprint};
  }
  async function deliver(user, fingerprint) {
    const current = preview(user);
    if (!current.enabled || !current.configured) throw new DeliveryError(403,"The single-recipient delivery pilot is disabled or not configured.");
    if (!current.available) throw new DeliveryError(409,"Today's delivery is already reserved or accepted. Verify the mailbox; no retry is available.");
    if (typeof fingerprint !== "string" || !/^[a-f0-9]{64}$/.test(fingerprint) || fingerprint !== current.fingerprint) {
      throw new DeliveryError(409,"The briefing changed. Generate and review a fresh preview before sending.");
    }
    const files = paths(current.day);
    try {
      fs.mkdirSync(directory,{recursive:true,mode:0o700});
      if (reportCalendarDate(now().toISOString()) !== current.day) throw new Error("Central day changed.");
      writeExclusive(files.reservation,{day:current.day,fingerprint,attemptedAt:now().toISOString()});
      // Flush the directory entry before contacting the provider.
      const directoryFd=fs.openSync(directory,"r");
      try { fs.fsyncSync(directoryFd); } finally { fs.closeSync(directoryFd); }
      const parentFd=fs.openSync(path.dirname(directory),"r");
      try { fs.fsyncSync(parentFd); } finally { fs.closeSync(parentFd); }
    } catch (error) {
      if (error.code === "EEXIST") throw new DeliveryError(409,"Today's delivery is already reserved.");
      throw new DeliveryError(503,"Unable to reserve delivery safely. No email was requested.");
    }
    try {
      const result = await send({subject:current.subject,text:current.text},[current.recipient]);
      if (!result?.sent || !result.id) throw new Error("Provider acceptance unconfirmed.");
      writeExclusive(files.receipt,{status:"accepted",fingerprint,acceptedAt:now().toISOString()});
      return {day:current.day,deliveryStatus:"accepted"};
    } catch {
      // The provider might have accepted the request even if no receipt was
      // received or saved. Never retry automatically or clear the reservation.
      throw new DeliveryError(503,"Delivery acceptance is uncertain. Check the recipient mailbox; today's reservation prevents retry.");
    }
  }
  return {preview,deliver};
}

module.exports = {createBvBriefDelivery,DeliveryError};
