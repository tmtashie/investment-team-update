"use strict";

// A narrowly supported cover format, corroborated by an early page's explicit
// period-end caption. Not investor ownership, authentication or financial data.
function quarterlyReportHeading(pdf) {
  if(!Array.isArray(pdf?.pages)||!Number.isSafeInteger(pdf.pageCount)||pdf.pageCount<2)return null;
  const pages=pdf.pages.filter(p=>Number.isSafeInteger(p?.pageNumber)&&p.pageNumber>=1&&p.pageNumber<=Math.min(3,pdf.pageCount));
  if(new Set(pages.map(p=>p.pageNumber)).size!==pages.length)return null;
  const normalize=value=>typeof value==="string"?value.replace(/\s+/g," ").trim():"";
  const cover=normalize(pages.find(p=>p.pageNumber===1)?.text);
  if(!cover||cover.length>220)return null;
  // Require the entire sparse cover. No filename, body mentions, fund family
  // names, fuzzy alias, arbitrary prefixes, or partial legal designations.
  const match=/^([A-Za-z][A-Za-z0-9 &.,'’()\/-]{2,150} (?:L\.P\.|LP|L\.L\.C\.|LLC|Ltd\.|Limited)) Quarterly Report Q([1-4]) (20\d{2})$/i.exec(cover);
  if(!match||!/\bfund\b/i.test(match[1]))return null;
  const [,vehicle,q,y]=match,quarter=Number(q),year=Number(y);
  const expected=year+"-"+String(quarter*3).padStart(2,"0")+"-"+(quarter===1||quarter===4?"31":"30");
  const periodPages=[];
  const escaped=vehicle.replace(/[.*+?^${}()|[\]\\]/g,"\\$&");
  const header=new RegExp("^"+escaped+" (?:Quarterly Report|Status of the Portfolio)\\b","i");
  for(const p of pages.filter(p=>p.pageNumber>1)){
    const early=normalize(p.text).slice(0,400);
    // A conflicting explicit legal-vehicle heading defeats cover corroboration.
    const otherHeader=/^([A-Za-z][A-Za-z0-9 &.,'’()\/-]{2,150}? (?:L\.P\.|LP|L\.L\.C\.|LLC|Ltd\.|Limited)) (?:Quarterly Report|Status of the Portfolio)\b/i.exec(early);
    if(otherHeader&&/\bfund\b/i.test(otherHeader[1])&&otherHeader[1].toLowerCase()!==vehicle.toLowerCase())return null;
    const dates=[...early.matchAll(/\bfor the period ended\s+(\d{1,2})\/(\d{1,2})\/(20\d{2})\b/gi)];
    for(const [,m,d,y2] of dates){
      const date=y2+"-"+m.padStart(2,"0")+"-"+d.padStart(2,"0");
      if(date!==expected)return null;
    }
    if(dates.length===1&&header.test(early))periodPages.push(p.pageNumber);
  }
  if(!periodPages.length)return null;
  return {vehicle,quarter,year,periodEnd:expected,coverPage:1,periodPages};
}
module.exports={quarterlyReportHeading};
