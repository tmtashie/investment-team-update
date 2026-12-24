"use strict";
const crypto=require("node:crypto");
const {quarterlyReportHeading}=require("./reportHeadingReview");

// All matches are excerpts for human comparison, never extracted balances.
// Heading cues only. Never infer ownership from a filename or assign amounts.
function statementScope(pdf) {
  const owners=new Set(), types=new Set(), pages=new Set();
  for(const page of (pdf.pages||[]).slice(0,3)){
    if(typeof page?.text!=="string" || !Number.isSafeInteger(page.pageNumber))continue;
    const text=page.text.slice(0,5000).replace(/\s+/g," ");
    const mark=type=>{types.add(type);pages.add(page.pageNumber);};
    if(/\b(?:partner.s? capital account statement|capital account statement|statement of (?:partner.s? |investor.s? )?capital account|individual partner statement|partners['’] capital statement)\b/i.test(text))mark("Partner account");
    // Some administrator statements are flattened into whitespace-separated
    // labels by the PDF parser. Require the complete early heading sequence,
    // exact fund legal suffix, explicit period label, and exact investor name
    // immediately followed by the capital table heading. This is still only a
    // name cue, not authentication, an account match, or authorization.
    if(page.pageNumber===1){
      const head=text.slice(0,700);
      const header=/\bpartners['’] capital statement name of fund [A-Za-z][A-Za-z0-9 &.,'’()\/-]{2,150} (?:L\.P\.|LP|L\.L\.C\.|LLC) period ended (?:January|February|March|April|May|June|July|August|September|October|November|December) (?:[1-9]|[12]\d|3[01]),? 20\d{2} investor (Lee (?:A\.? )?Beaman|Beaman Ventures(?: ?[,]? (?:L\.P\.|LP))?) change in partner['’]s capital\b/gi;
      const matches=[...head.matchAll(header)];
      if(matches.length===1&&(head.match(/\bname of fund\b/gi)||[]).length===1&&(head.match(/\binvestor\b/gi)||[]).length===1){
        owners.add(/^Lee/i.test(matches[0][1])?"Lee Beaman":"Beaman Ventures");
        mark("Partner account");
      }
    }
    if(/\b(?:consolidated financial statements|financial statements|statement of assets and liabilities|balance sheets?)\b/i.test(text))mark("Financial statements");
    if(/\b(?:quarterly report|investor letter|quarterly update)\b/i.test(text))mark("Issuer report");
    if(/\b(?:investment summary file|valuation (?:statement|report|summary)|appraisal report)\b/i.test(text))mark("Investment summary or valuation");
    for(const m of text.matchAll(/\b(?:investor(?:s|\(s\))?(?: name)?|limited partner(?: name)?|partner name|account name|shareholder)\s*[:\-]\s*(Beaman Ventures|Lee (?:A\.? )?Beaman)\b/gi)){
      owners.add(/^Lee/i.test(m[1])?"Lee Beaman":"Beaman Ventures");
      pages.add(page.pageNumber);
    }
  }
  return {types:[...types],owners:[...owners],pages:[...pages]};
}

async function statementReview(payload,extract){
  if(!payload||Object.keys(payload).length!==1||typeof payload.fileData!=="string"||
     payload.fileData.length>6990508||!/^[A-Za-z0-9+/]+={0,2}$/.test(payload.fileData))throw Error("Invalid upload");
  const bytes=Buffer.from(payload.fileData,"base64");
  if(bytes.length>5242880||bytes.toString("base64")!==payload.fileData||bytes.subarray(0,5).toString()!=="%PDF-")throw Error("Invalid PDF");
  const pdf=await extract({filename:"statement.pdf",mimeType:"application/pdf",fileData:payload.fileData});
  const scope=statementScope(pdf);
  const reportHeading=quarterlyReportHeading(pdf);
  return {...(scope.pages.length?{scope}:{}),...(reportHeading?{reportHeading}:{}),digest:crypto.createHash("sha256").update(bytes).digest("hex"),...statementEvidence(pdf)};
}

function statementEvidence(pdf){
  if(!Array.isArray(pdf?.pages))throw Error("No readable evidence");
  const topics=[
    ["Owner and vehicle",/\b(?:investor|limited partner|partner name|account name|fund name|shareholder|investment summary|partnership)\b/i],
    ["Period",/\b(?:as of|period ended|quarter ended|year ended|Q[1-4]|[1-4]Q\d{2}|20\d\d)\b/i],
    ["Balances",/\b(?:capital account|balance|net asset value|NAV|fair (?:market )?value|implied value|valuation|appraisal|equity)\b/i],
    ["Capital flows",/\b(?:contributions?|distributions?|capital returned|commitments?|capital called|paid.in)\b/i],
    ["Operations",/\b(?:revenue|EBITDA|operating income|net income|net loss|profit)\b/i]
  ];
  const sections=topics.map(([label])=>({label,items:[]}));
  const rows={label:"Financial table rows · verify column headings",items:[]};
  let remaining=100000,limited=false;
  for(const page of (pdf.pages||[]).slice(0,100)){
    if(!Number.isSafeInteger(page.pageNumber)||page.pageNumber<1||typeof page.text!=="string")continue;
    if(page.text.length>remaining)limited=true;
    const lines=page.text.slice(0,remaining).split(/\r?\n/);
    remaining-=Math.min(remaining,page.text.length);
    for(const raw of lines){
      const line=raw.trim().replace(/\s+/g," ");
      // Table labels and data may be on separate lines. Never assign a column
      // or reconcile conflicting totals from flattened text.
      if(line.match(/(?:\$\s*\(?-?\d[\d,.]*|\b\d{1,3}(?:,\d{3})+\b)/g)?.length>=2){
        let pos=0;
        while(pos<line.length){
          const offset=line.slice(pos).search(/\$\s*\(?-?\d|\b\d{1,3},\d{3}/);
          if(offset<0)break;
          if(rows.items.length>=8){limited=true;break;}
          const start=Math.max(0,pos+offset-100);
          pos=start+600;
          if(start||line.length>start+600)limited=true;
          rows.items.push({page:page.pageNumber,text:(start?"…":"")+line.slice(start,start+600)+(line.length>start+600?"…":"")});
        }
      }
      for(const [i,[,pattern]] of topics.entries()){
        let cursor=0;
        while(cursor<line.length){
          const offset=line.slice(cursor).search(pattern);
          if(offset<0)break;
          const at=cursor+offset;
          const items=sections[i].items;
          if(items.length>=6){limited=true;break;}
          const start=Math.max(0,at-90);
          cursor=start+320;
          if(start||cursor<line.length)limited=true;
          items.push({page:page.pageNumber,text:(start?"…":"")+line.slice(start,start+320)+(line.length>start+320?"…":"")});
        }
      }
    }
    if(!remaining)break;
  }
  sections.push(rows);
  if(!sections.some(s=>s.items.length))throw Error("No readable evidence");
  const quarter=require("./quarterEvidence").quarterEvidence(pdf);
  const operating=require("./operatingHistory").operatingHistory(pdf);
  return {sections,...(operating.length?{operating}:{}),...(quarter?{quarter}:{}),
    limited:limited||pdf.pages.length>100||pdf.pages.length<pdf.pageCount||!!pdf.diagnostics?.financialImageHeavyPages?.length};
}
// Only read pages already extracted for this exact inspected source.
function historicalEvidence(pdf,message,attachment){
  if(pdf?.error||!attachment?.id||!attachment.contentBytes||
    message.pdfAttachments.filter(a=>(a.id||a.name)===attachment.id).length!==1)return null;
  try{
    const evidence=statementEvidence(pdf);
    const scope=statementScope(pdf);
    return {...(scope.pages.length?{scope}:{}),limited:evidence.limited,operating:evidence.operating,...(evidence.quarter?{quarter:evidence.quarter}:{}),sections:evidence.sections.filter(s=>s.items.length)};
  }catch{return null;}
}
module.exports={statementScope,statementReview,statementEvidence,historicalEvidence};
