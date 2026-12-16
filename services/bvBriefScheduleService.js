const {reportCalendarDate}=require("../public/aiUpdateSafety");
const clockFormatter=new Intl.DateTimeFormat("en-US",{timeZone:"America/Chicago",hour:"2-digit",minute:"2-digit",hourCycle:"h23"});

function centralClock(date) {
  const parts=Object.fromEntries(clockFormatter.formatToParts(date).map(p=>[p.type,p.value]));
  return Number(parts.hour)*60+Number(parts.minute);
}
function parseTime(value) {
  if (typeof value!=="string" || !/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(value)) return null;
  const [hour,minute]=value.split(":").map(Number);
  // No window crossing midnight: the reservation is scoped to a Central calendar day.
  const minutes=hour*60+minute;
  return minutes<=1425 ? minutes : null;
}
// No automatic delivery when the mailbox checkpoint cannot support a current
// briefing. This is deliberately stricter than the manual reviewed-send path.
function monitorReadiness(health, date) {
  if (!health || health.enabled!==true || health.configured!==true) return "monitor-unavailable";
  if (health.lockActive || health.status==="running") return "monitor-running";
  if (health.status==="error" || health.counts?.failed!==0) return "monitor-failed-or-unconfirmed";
  if (health.backlogRemaining || health.status==="catching-up") return "monitor-backlog";
  if (health.status!=="idle") return "monitor-unavailable";
  const timestamp=value=>typeof value==="string" ? Date.parse(value) : NaN;
  const nowMs=date.getTime(), checkpoint=timestamp(health.checkpointAt), completed=timestamp(health.lastCompletedAt);
  if (!Number.isFinite(nowMs) || !Number.isFinite(checkpoint) || !Number.isFinite(completed) ||
      checkpoint>nowMs || completed>nowMs || nowMs-checkpoint>45*60000 || nowMs-completed>45*60000) return "monitor-stale-or-unconfirmed";
  return "ready";
}

function createBvBriefSchedule({config,delivery,getMonitorHealth,now=()=>new Date(),onOutcome=()=>{}}) {
  let busy=false;
  let lastOutcome=null;
  let finishedDay="";
  function current() {
    const c=config();
    const time=parseTime(c.time);
    const recipient=String(c.recipient||"").trim().toLowerCase();
    const approved=String(c.approvedRecipient||"").trim().toLowerCase();
    const user=c.user;
    const configured=Boolean(time!==null && recipient && recipient===approved && user?.email===recipient && user.role==="master-editor" && c.pilotEnabled===true && c.mailConfigured===true);
    return {enabled:c.enabled===true,configured,time:time===null?"":c.time,minutes:time,user,recipient};
  }
  function readiness() {
    try { return monitorReadiness(typeof getMonitorHealth==="function" ? getMonitorHealth() : null,now()); }
    catch { return "monitor-unavailable"; }
  }
  function status() {
    const c=current();
    return {enabled:c.enabled,configured:c.configured,time:c.time,timezone:"America/Chicago",windowMinutes:15,monitorReadiness:readiness(),lastOutcome};
  }
  async function tick() {
    if (busy) return "busy";
    const c=current();
    if (!c.enabled || !c.configured) return "disabled";
    const date=now();
    const day=reportCalendarDate(date.toISOString());
    const minute=centralClock(date);
    if (!day || minute<c.minutes || minute>=c.minutes+15 || day===finishedDay) return "outside-window";
    busy=true;
    const record=(outcome)=>{
      lastOutcome={day,outcome,at:now().toISOString()};
      onOutcome(outcome);
      return outcome;
    };
    try {
      const preview=delivery.preview(c.user);
      if (preview.day!==day || preview.recipient!==c.recipient) return record("preview-unavailable");
      if (!preview.available) {
        if (["accepted","reserved-or-uncertain"].includes(preview.deliveryStatus)) {
          finishedDay=day;
          return record(preview.deliveryStatus==="accepted"?"already-accepted":"reserved-or-uncertain");
        }
        return record("preview-unavailable");
      }
      // Wait for a current, complete checkpoint inside the scheduled window.
      // Do not reserve a delivery or call the provider while monitoring is unhealthy.
      if (readiness()!=="ready") return record("monitor-not-ready");
      // This path is only available under the separately approved scheduling
      // configuration. It uses the same exact-content and once-daily guards.
      await delivery.deliver(c.user,preview.fingerprint);
      finishedDay=day;
      return record("accepted");
    } catch {
      // No automatic retry after an ambiguous provider call: the durable
      // reservation blocks it even across a process restart. Preflight failure
      // can be checked again inside the window without sending blindly.
      return record("check-status");
    } finally { busy=false; }
  }
  return {status,tick};
}
module.exports={createBvBriefSchedule,parseTime,monitorReadiness};
