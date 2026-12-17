"use strict";
const money=new Intl.NumberFormat("en-US",{style:"currency",currency:"USD",maximumFractionDigits:0});
function metric(data,cik,tag,row){
  if(![cik,Number(cik),String(Number(cik))].includes(data?.cik) ||
    data.taxonomy!=="us-gaap" || data.tag!==tag || !Array.isArray(data.units?.USD)) return null;
  const annual=row.form==="10-K";
  if(!annual && row.form!=="10-Q") return null;
  const entries=data.units.USD.filter(f=>f?.accn===row.id && f.form===row.form &&
    f.filed===row.date && [f.start,f.end].every(d=>typeof d==="string" &&
      /^\d{4}-\d{2}-\d{2}$/.test(d) && Number.isFinite(Date.parse(d)) &&
      new Date(d).toISOString().slice(0,10)===d));
  const length=f=>(Date.parse(f.end)-Date.parse(f.start))/86400000+1;
  const periods=entries.filter(f=>annual?length(f)>=360 && length(f)<=373:length(f)>=88 && length(f)<=99);
  const current=periods.filter(f=>f.end===row.end);
  if(current.length!==1 || row.end>row.date) return null;
  const a=current[0];
  const previous=periods.filter(f=>{
    const gap=(Date.parse(a.end)-Date.parse(f.end))/86400000;
    return gap>=360 && gap<=373 && Math.abs(length(a)-length(f))<=2;
  });
  if(previous.length!==1) return null;
  const b=previous[0];
  if(![a.val,b.val,a.val-b.val].every(Number.isSafeInteger)) return null;
  const income=tag==="NetIncomeLoss";
  const trend=a.val===b.val?"unchanged":income && a.val<0 && b.val<0?
    (a.val>b.val?"loss narrowed":"loss widened"):income && a.val>0 && b.val<0?
    "loss to profit":income && a.val<0 && b.val>0?"profit to loss":a.val>b.val?"up":"down";
  return (income?"Net income":"Revenue")+" ("+trend+"): "+money.format(a.val)+" vs "+money.format(b.val)+" a year earlier";
}
async function enrich(rows,cik,get){
  const reports=rows.filter(r=>r.end && ["10-K","10-Q"].includes(r.form)).slice(0,5);
  if(!reports.length) return;
  for(const tag of ["NetIncomeLoss","RevenueFromContractWithCustomerExcludingAssessedTax"]){
    try {
      const data=await get("https://data.sec.gov/api/xbrl/companyconcept/CIK"+cik+"/us-gaap/"+tag+".json");
      for(const row of reports){
        const result=metric(data,cik,tag,row);
        if(result) row.analysis=(row.analysis||"")+" · "+result;
      }
    } catch { /* Keep filing links available if the optional concept is absent. */ }
  }
  for(const row of reports) row.analysis=(row.form==="10-Q"?"Quarter":"Year")+" ended "+row.end+
    (row.analysis||" · No verified year-over-year comparison");
}
module.exports={metric,enrich};
