"use strict";
// Issuer-level only: never infer a position or send portfolio data.
const cik = "0001847064";
const topics = new Map([
  ["1.01","a significant agreement"],["1.02","termination of a significant agreement"],
  ["2.01","an acquisition or sale of assets"],["2.02","financial results"],
  ["2.03","a financial obligation"],["2.06","a material impairment"],
  ["3.01","exchange listing status"],["3.02","an unregistered sale of equity"],
  ["4.01","a change in auditors"],["4.02","a warning about reliance on prior financial reports"],
  ["5.02","directors, executives or compensation"],["7.01","a Regulation FD disclosure"]
]);
function filingTopics(r,i) {
  if (!r.form[i].startsWith("8-K") || !Array.isArray(r.items) ||
      r.items.length !== r.form.length || typeof r.items[i] !== "string") return "";
  const labels = r.items[i].split(",").map(code=>topics.get(code.trim())).filter(Boolean);
  return labels.length ? " · Topics: "+[...new Set(labels)].join("; ") : "";
}
const issuers = new Map([["PSQH",cik],["AAPL","0000320193"],["MSFT","0000789019"]]);
function filings(payload,symbol="PSQH") {
  const expected=issuers.get(symbol);
  if (!expected) throw new Error("Unknown issuer");
  const r = payload?.filings?.recent;
  if (![expected,String(Number(expected)),Number(expected)].includes(payload?.cik) || !Array.isArray(r?.form) ||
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
    const end=Array.isArray(r.reportDate) && r.reportDate.length===r.form.length &&
      typeof r.reportDate[i]==="string" && /^\d{4}-\d{2}-\d{2}$/.test(r.reportDate[i]) ? r.reportDate[i] : "";
    rows.push({form,date,id,end,topics:filingTopics(r,i),url:"https://www.sec.gov/Archives/edgar/data/"+Number(expected)+"/"+id.replaceAll("-","")+"/"+id+"-index.html"});
  });
  return rows.sort((a,b)=>b.date.localeCompare(a.date));
}

function createReader({userAgent,request=globalThis.fetch,now=Date.now,symbol="PSQH"}) {
  const expected=issuers.get(symbol);
  if (!expected) throw new Error("Unknown issuer");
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
      const response = await request("https://data.sec.gov/submissions/CIK"+expected+".json",{
        headers:{"User-Agent":userAgent},redirect:"error",signal:AbortSignal.timeout(8000)
      });
      if (!response.ok) throw new Error("SEC temporarily unavailable");
      const rows = filings(await response.json(),symbol);
      await require("./earningsReview").enrich(rows,expected,async url=>{
        const result=await request(url,{headers:{"User-Agent":userAgent},redirect:"error",signal:AbortSignal.timeout(8000)});
        if(!result.ok) throw new Error("Concept unavailable");
        return result.json();
      });
      snapshot = {checkedAt:new Date(now()).toISOString(),rows};
      next = now()+900000;
      return snapshot;
    })();
    try { return await pending; } finally { pending = undefined; }
  };
}
module.exports = {filings,createReader};

// Same calendar window for every preview and delivery on a Chicago day.
function filingBrief(snapshot, now = Date.now(), symbol="PSQH") {
  const age = now - Date.parse(snapshot?.checkedAt);
  const heading = "\n\n" + (symbol==="PSQH"?"PSQ Holdings":symbol) + " — issuer filings only";
  if (!Number.isFinite(age) || age < 0 || age > 90*60000)
    return heading+"\nSEC data unavailable or stale. Check EDGAR.";
  const parts = new Intl.DateTimeFormat("en-US",{timeZone:"America/Chicago",year:"numeric",month:"numeric",day:"numeric"}).formatToParts(now);
  const {year,month,day} = Object.fromEntries(parts.map(p=>[p.type,Number(p.value)]));
  const date = new Date(Date.UTC(year,month-1,day-1)).toISOString().slice(0,10);
  const rows = snapshot.rows.filter(r=>r.date===date);
  if (!rows.length) return "";
  const labels = {"10-Q":"Quarterly report","10-K":"Annual report","8-K":"Current report"};
  return [heading+" · "+date,"Review the filing before drawing conclusions about the business.",
    ...rows.map(r=>labels[r.form.split("/")[0]]+(r.form.endsWith("/A")?" amendment":"")+" ("+r.form+")"+(r.topics || "")+(r.analysis?" · "+r.analysis:"")+" "+r.url)
  ].join("\n");
}
module.exports.filingBrief = filingBrief;

// Compare only same-filing USD facts for calendar quarters or years.
function compareIncome(payload, filing, end) {
  if (![cik,"1847064",1847064].includes(payload?.cik) ||
      !/^10-(Q|K)$/.test(filing.form) || !/^\d{10}-\d{2}-\d{6}$/.test(filing.id) ||
      !/^\d{4}-(03-31|06-30|09-30|12-31)$/.test(end) ||
      (filing.form==="10-K") !== end.endsWith("12-31")) return null;
  const facts=payload.facts?.["us-gaap"]?.NetIncomeLoss?.units?.USD;
  if (!Array.isArray(facts)) return null;
  const start={"03-31":"01-01","06-30":"04-01","09-30":"07-01","12-31":"01-01"}[end.slice(5)];
  function value(year) {
    const matches=facts.filter(f=>f?.accn===filing.id && f.form===filing.form &&
      f.start===year+"-"+start && f.end===year+"-"+end.slice(5));
    return matches.length===1 && Number.isSafeInteger(matches[0].val) ? matches[0].val : null;
  }
  const year=Number(end.slice(0,4)), current=value(year), prior=value(year-1);
  if (current===null || prior===null || !Number.isSafeInteger(current-prior)) return null;
  const change=current===prior?"unchanged":current>0 && prior<0?"loss to profit":
    current<0 && prior>0?"profit to loss":current<0 && prior<0?
    (current>prior?"loss narrowed":"loss widened"):(current>prior?"net income increased":"net income decreased");
  return {current,prior,delta:current-prior,change};
}
module.exports.compareIncome=compareIncome;
