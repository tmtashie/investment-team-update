"use strict";
// Issuer-level only: never infer a position or send portfolio data.
const cik = "0001847064";
function filings(payload) {
  const r = payload?.filings?.recent;
  if (![cik,"1847064",1847064].includes(payload?.cik) || !Array.isArray(r?.form) ||
      !["filingDate","accessionNumber"].every(k => Array.isArray(r[k]) && r[k].length === r.form.length))
    throw new Error("Unexpected SEC issuer or filing data");
  const seen = new Set();
  const rows = [];
  r.form.forEach((form,i) => {
    if (typeof form !== "string" || !/^(10-K|10-Q|8-K)(\/A)?$/.test(form)) return;
    const date = r.filingDate[i], id = r.accessionNumber[i];
    if (typeof id !== "string" || !/^\d{10}-\d{2}-\d{6}$/.test(id) ||
        typeof date !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(date) ||
        !Number.isFinite(Date.parse(date)) || new Date(date).toISOString().slice(0,10) !== date)
      throw new Error("Invalid SEC filing metadata");
    if (seen.has(id)) return;
    seen.add(id);
    rows.push({form,date,id,url:"https://www.sec.gov/Archives/edgar/data/1847064/"+id.replaceAll("-","")+"/"+id+"-index.html"});
  });
  return rows.sort((a,b)=>b.date.localeCompare(a.date));
}

function createReader({userAgent,request=globalThis.fetch,now=Date.now}) {
  if (!/^[- .a-zA-Z0-9]+ [\w.+-]+@[\w.-]+\.[a-zA-Z]+$/.test(userAgent))
    throw new Error("An approved SEC organization and contact are required");
  let pending, snapshot, next = 0;
  return async function read() {
    if (pending) return pending;
    if (now() < next) {
      if (snapshot) return snapshot;
      throw new Error("SEC temporarily unavailable");
    }
    snapshot = undefined;
    next = now()+60000;
    pending = (async () => {
      const response = await request("https://data.sec.gov/submissions/CIK"+cik+".json",{
        headers:{"User-Agent":userAgent},redirect:"error",signal:AbortSignal.timeout(8000)
      });
      if (!response.ok) throw new Error("SEC temporarily unavailable");
      const rows = filings(await response.json());
      snapshot = {checkedAt:new Date(now()).toISOString(),rows};
      next = now()+900000;
      return snapshot;
    })();
    try { return await pending; } finally { pending = undefined; }
  };
}
module.exports = {filings,createReader};

// Same calendar window for every preview and delivery on a Chicago day.
function filingBrief(snapshot, now = Date.now()) {
  const age = now - Date.parse(snapshot?.checkedAt);
  const heading = "\n\nPSQ Holdings — issuer filings only";
  if (!Number.isFinite(age) || age < 0 || age > 90*60000)
    return heading+"\nSEC data unavailable or stale. Check EDGAR.";
  const parts = new Intl.DateTimeFormat("en-US",{timeZone:"America/Chicago",year:"numeric",month:"numeric",day:"numeric"}).formatToParts(now);
  const {year,month,day} = Object.fromEntries(parts.map(p=>[p.type,Number(p.value)]));
  const date = new Date(Date.UTC(year,month-1,day-1)).toISOString().slice(0,10);
  const rows = snapshot.rows.filter(r=>r.date===date);
  if (!rows.length) return "";
  const labels = {"10-Q":"Quarterly report","10-K":"Annual report","8-K":"Current report"};
  return [heading+" · "+date,"Review the filing before drawing conclusions about the business.",
    ...rows.map(r=>labels[r.form.split("/")[0]]+(r.form.endsWith("/A")?" amendment":"")+" ("+r.form+") "+r.url)
  ].join("\n");
}
module.exports.filingBrief = filingBrief;
