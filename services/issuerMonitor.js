"use strict";
const {createReader,filingBrief}=require("./psqFilings");
const {buildBvPublicStockReporting}=require("../public/aiUpdateSafety");
function eligible(records) {
  const selected=new Set();
  for(const row of buildBvPublicStockReporting(records)){
    if(!["Approved","Active","Funded","Partially Realized"].includes(row.status) ||
       row.similarPrivateRecord || row.exchange.toUpperCase()!=="NASDAQ") continue;
    const name=row.company.toLowerCase();
    if(row.ticker==="AAPL" && ["apple","apple inc","apple inc."].includes(name)) selected.add("AAPL");
    if(row.ticker==="MSFT" && ["microsoft","microsoft corporation","microsoft corp."].includes(name)) selected.add("MSFT");
  }
  return [...selected];
}
function monitor({records,userAgent,reader=createReader}) {
  const cache=new Map(), readers=new Map();
  return {
    async refresh(){
      const symbols=eligible(records());
      for(const symbol of symbols){
        try {
          if(!readers.has(symbol)) readers.set(symbol,reader({symbol,userAgent}));
          const snapshot=await readers.get(symbol)();
          if(!snapshot.rows.some(r=>["10-Q","10-K"].includes(r.form))) throw new Error();
          cache.set(symbol,snapshot);
        } catch {cache.delete(symbol);}
      }
      return {eligible:symbols.length,verified:symbols.filter(s=>cache.has(s)).length};
    },
    brief(now){
      return eligible(records()).map(s=>filingBrief(cache.get(s),now,s)).join("");
    }
  };
}
module.exports={monitor,eligible};
