"use strict";
// Recognize an explicit manager summary only. No attribution from filenames,
// sender identities, or capital-call language elsewhere in the letter.
function quarterEvidence(pdf){
  if(!Array.isArray(pdf?.pages)||pdf.pages.length>100||pdf.pageCount>pdf.pages.length)return null;
  let found=null,budget=150000;
  for(const page of pdf.pages){
    if(!Number.isSafeInteger(page.pageNumber)||page.pageNumber<1||typeof page.text!=="string")return null;
    budget-=page.text.length;
    if(budget<0)return null;
    const text=page.text.replace(/[\u200b\ufeff]/g,"").replace(/\s+/g," ");
    const pattern=/\bas of the end of ([1-4])Q(20\d\d|\d\d), (Fund [IVX]+(?:-[A-Z])?) is (\d{1,3}(?:\.\d+)?)% called with \$([\d]+(?:\.\d+)?)mm invested across (\d+) companies, with (\d+) currently active(?:, of which \d+ are core positions)?\. (?:As of quarter end, )?the portfolio is held at \$([\d]+(?:\.\d+)?)mm, representing (\d+(?:\.\d+)?)x MOIC and ([+-]?\d+(?:\.\d+)?)% IRR \(gross, unaudited\)/gi;
    for(const match of text.matchAll(pattern)){
      if(found)return null;
      const [quote,q,y,fund,called,invested,total,active,value,moic,irr]=match;
      const year=y.length===2?2000+Number(y):Number(y);
      if(+called>100||+active>+total||[invested,total,value,moic,irr].some(n=>!Number.isFinite(+n)||n.length>12))return null;
      found={quote,page:page.pageNumber,period:year*4+Number(q)-1,label:"Q"+q+" "+year,fund:fund.toUpperCase(),
        called:+called,invested:+invested,value:+value,moic:+moic,irr:+irr,total:+total,active:+active};
    }
  }
  return found;
}
module.exports={quarterEvidence};
