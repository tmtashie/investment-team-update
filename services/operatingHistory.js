"use strict";
// Only explicit actual quarterly USD statements. Never infer periods from
// file names, senders, or the quarter in a different sentence.
function operatingHistory(pdf){
  if(!Array.isArray(pdf?.pages)||pdf.pages.length>100||pdf.pageCount>pdf.pages.length)return [];
  const points=new Map();
  let budget=150000;
  for(const page of pdf.pages){
    if(!Number.isSafeInteger(page.pageNumber)||page.pageNumber<1||typeof page.text!=="string")return [];
    budget-=page.text.length;
    if(budget<0)return [];
    const text=page.text.replace(/[\u200b\ufeff]/g,"").replace(/\s+/g," ").trim();
    if(/\b(?:in (?:thousands|millions|billions)|USD (?:000s|mm)|pro forma|forecast|projection[s]?|budget|guidance|CAD|AUD|NZD|HKD|SGD|EUR|GBP|year.to.date|YTD)\b/i.test(text))continue;
    const re=/(?:^|[.!?;]\s+)((?:Q[1-4] 20\d\d|[1-4]Q(?:20)?\d\d)) (?:actual |reported )?(revenue|net revenue|operating income|net income|EBITDA|adjusted EBITDA)(?: was |: | totaled )(?:USD \$?|\$)(-?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{1,2}))?(?:\s?(million|thousand|mm|m|k))?(?=$|[.!?;](?: |$))/gi;
    for(const m of text.matchAll(re)){
      const q=m[1].toUpperCase(),quarter=Number(q.startsWith("Q")?q[1]:q[0]),year=2000+Number(q.slice(-2));
      const metric=m[2].toLowerCase(),period=year*4+quarter-1;
      const scale=({million:1000000,mm:1000000,m:1000000,k:1000,thousand:1000})[m[6]?.toLowerCase()]||1;
      const cents=Number(m[4].replace(/,/g,"")+(m[5]||"").padEnd(2,"0"))*scale*(m[3]?-1:1);
      const key=period+":"+metric;
      if(!Number.isSafeInteger(cents)||(points.has(key)&&points.get(key)?.cents!==cents)){
        points.set(key,null);continue;
      }
      points.set(key,{period,label:"Q"+quarter+" "+year,metric,cents,page:page.pageNumber,quote:m[0].slice(m[0].indexOf(m[1]))});
      if(points.size>40)return [];
    }
  }
  return [...points.values()].filter(Boolean).sort((a,b)=>a.period-b.period);
}
module.exports={operatingHistory};
