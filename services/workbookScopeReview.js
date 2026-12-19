"use strict";
const crypto=require("node:crypto");
const zlib=require("node:zlib");
const {Worker,isMainThread,parentPort,workerData}=require("node:worker_threads");

const MAX_BYTES=1024*1024,MAX_EXPANDED=8*1024*1024,MAX_ENTRY=2*1024*1024;
const MAX_ROWS=500,MAX_COLS=128;
const OWNERS=["Beaman Ventures LP","Beaman Ventures, LP","Lee Beaman","Lee A. Beaman"];
const invalid=()=>Object.assign(Error("Workbook is not eligible for the bounded scope review."),{statusCode:400});
const crcTable=Array.from({length:256},(_,index)=>{
  let crc=index;
  for(let bit=0;bit<8;bit++)crc=crc&1?(crc>>>1)^0xedb88320:crc>>>1;
  return crc>>>0;
});
function crc32(buf){
  let crc=0xffffffff;
  for(const b of buf)crc=(crc>>>8)^crcTable[(crc^b)&255];
  return (crc^0xffffffff)>>>0;
}

// Accept a deliberately narrow, small, plain XLSX ZIP profile. No ZIP64,
// encryption, streamed descriptors, overlapping entries, ambiguity, active
// content, external links or expansion beyond verified bounded sizes.
function validatePackage(bytes){
  if(!Buffer.isBuffer(bytes)||bytes.length<22||bytes.length>MAX_BYTES)throw invalid();
  const end=bytes.length-22;
  if(bytes.readUInt32LE(end)!==0x06054b50||bytes.readUInt16LE(end+4)||bytes.readUInt16LE(end+6)||bytes.readUInt16LE(end+20))throw invalid();
  const n=bytes.readUInt16LE(end+10),directorySize=bytes.readUInt32LE(end+12),start=bytes.readUInt32LE(end+16);
  if(!n||n>128||bytes.readUInt16LE(end+8)!==n||start+directorySize!==end)throw invalid();
  let offset=start,total=0;
  const names=new Set(),ranges=[];
  let contentTypes="";
  for(let i=0;i<n;i++){
    if(offset+46>end||bytes.readUInt32LE(offset)!==0x02014b50)throw invalid();
    const flags=bytes.readUInt16LE(offset+8),method=bytes.readUInt16LE(offset+10);
    const crc=bytes.readUInt32LE(offset+16),compressed=bytes.readUInt32LE(offset+20),size=bytes.readUInt32LE(offset+24);
    const nl=bytes.readUInt16LE(offset+28),el=bytes.readUInt16LE(offset+30),cl=bytes.readUInt16LE(offset+32);
    const local=bytes.readUInt32LE(offset+42),next=offset+46+nl+el+cl;
    if(next>end||!nl||nl>240||bytes.readUInt16LE(offset+34)||flags&~0x806||![0,8].includes(method)||
       compressed>MAX_BYTES||size>MAX_ENTRY||(total+=size)>MAX_EXPANDED||local+30>start)throw invalid();
    const nameBytes=bytes.subarray(offset+46,offset+46+nl),name=nameBytes.toString("ascii");
    // Allow only simple OOXML names (no names from outside the workbook).
    if(nameBytes.some(b=>b>127)||!/^[A-Za-z0-9_./\[\]-]+$/.test(name)||name.includes("..")||name.startsWith("/")||
       name.includes("//")||name.endsWith("/")||names.has(name.toLowerCase())||
       /(?:externalLinks|vbaProject|activeX|embeddings|macrosheet|customUI|connections)/i.test(name)||
       (/\.bin$/i.test(name)&&!/^xl\/printerSettings\/printerSettings\d+\.bin$/i.test(name)))throw invalid();
    names.add(name.toLowerCase());
    // Reject alternate ZIP metadata (including ZIP64). Permit only the
    // standard Microsoft local growth-hint zero padding after validation.
    if(el||cl||bytes.readUInt32LE(local)!==0x04034b50||
       bytes.readUInt16LE(local+6)!==flags||bytes.readUInt16LE(local+8)!==method||
       bytes.readUInt32LE(local+14)!==crc||bytes.readUInt32LE(local+18)!==compressed||
       bytes.readUInt32LE(local+22)!==size||bytes.readUInt16LE(local+26)!==nl)throw invalid();
    const extra=bytes.readUInt16LE(local+28),extraStart=local+30+nl;
    if(extra>1024||extraStart+extra>start)throw invalid();
    if(extra){
      const pad=bytes.subarray(extraStart,extraStart+extra);
      if(extra<8||pad.readUInt16LE(0)!==0xa220||pad.readUInt16LE(2)!==extra-4||
         pad.readUInt16LE(4)!==0xa028||pad.readUInt16LE(6)!==extra-8||
         pad.subarray(8).some(b=>b!==0))throw invalid();
    }
    const data=extraStart+extra,finish=data+compressed;
    if(finish>start||!bytes.subarray(local+30,extraStart).equals(nameBytes))throw invalid();
    ranges.push([local,finish]);
    let raw;
    try{
      raw=method===0?bytes.subarray(data,finish):zlib.inflateRawSync(bytes.subarray(data,finish),{maxOutputLength:Math.max(1,size)});
    }catch{throw invalid();}
    if(raw.length!==size||crc32(raw)!==crc)throw invalid();
    if(/\.(?:xml|rels)$/i.test(name)){
      const xml=raw.toString("utf8");
      if(/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(xml)||/\bTargetMode\s*=\s*["']External["']/i.test(xml))throw invalid();
      if(name==="[Content_Types].xml")contentTypes=xml;
    }
    offset=next;
  }
  ranges.sort((a,b)=>a[0]-b[0]);
  if(offset!==end||ranges[0]?.[0]!==0||ranges.some((r,i)=>i&&r[0]!==ranges[i-1][1])||
     ranges.at(-1)?.[1]!==start||!names.has("xl/workbook.xml")||!names.has("xl/_rels/workbook.xml.rels")||
     !contentTypes.includes("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")||
     /macroenabled|vbaProject|externalLink|oleObject/i.test(contentTypes))throw invalid();
  return true;
}

const norm=v=>String(v||"").trim().replace(/\s+/g," ").toLowerCase();
function periodCue(name,period){
  const monthNames=["January","February","March","April","May","June","July","August","September","October","November","December"];
  const wanted=/^(20\d\d)-(0[1-9]|1[0-2])$/.exec(period||"");
  if(!wanted)return false;
  const matches=[...String(name).matchAll(/\b(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+(20\d{2})\b/gi)];
  if(matches.length!==1)return false;
  const month=monthNames.findIndex(m=>m.toLowerCase().startsWith(matches[0][1].toLowerCase()))+1;
  return matches[0][2]===wanted[1]&&month===Number(wanted[2]);
}

function scopeFromWorkbook(wb,{sheet,owner,period}){
  if(!Array.isArray(wb?.SheetNames)||!Array.isArray(wb?.Workbook?.Sheets)||
     wb.SheetNames.length>64||wb.Workbook.Sheets.length!==wb.SheetNames.length||
     new Set(wb.SheetNames).size!==wb.SheetNames.length)throw invalid();
  const visible=[];
  for(let i=0;i<wb.SheetNames.length;i++){
    const name=wb.SheetNames[i],meta=wb.Workbook.Sheets[i];
    if(typeof name!=="string"||!name||name.length>31||meta?.name!==name||![0,1,2].includes(meta.Hidden??0))throw invalid();
    if((meta.Hidden??0)===0)visible.push(name);
  }
  // Only sheet labels are returned, never spreadsheet rows or cached/formula values.
  const result={visibleSheets:visible,hiddenSheetCount:wb.SheetNames.length-visible.length};
  if(!sheet)return {...result,status:"selection-required"};
  if(!visible.includes(sheet)||!OWNERS.includes(owner)||!/^20\d\d-(0[1-9]|1[0-2])$/.test(period||""))throw invalid();
  if(!periodCue(sheet,period))return {...result,sheet,owner,period,status:"period-unconfirmed",matchCells:[]};
  const ws=wb.Sheets?.[sheet];
  if(!ws||typeof ws!=="object")throw invalid();
  const matches=[];
  let truncated=Boolean(ws["!fullref"]&&ws["!fullref"]!==ws["!ref"]);
  const range=ws["!fullref"]||ws["!ref"]||"";
  const last=/([A-Z]+)(\d+)$/.exec(range);
  const columnNumber=s=>[...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  if(!last||Number(last[2])>MAX_ROWS||columnNumber(last[1])>MAX_COLS)truncated=true;
  const hiddenRowsOrColumns=Boolean(ws["!rows"]?.some(row=>row?.hidden)||ws["!cols"]?.some(col=>col?.hidden));
  for(const [address,cell] of Object.entries(ws)){
    const m=/^([A-Z]{1,3})([1-9]\d{0,5})$/.exec(address);
    if(!m||Number(m[2])>MAX_ROWS||columnNumber(m[1])>MAX_COLS||ws["!rows"]?.[Number(m[2])-1]?.hidden||ws["!cols"]?.[columnNumber(m[1])-1]?.hidden)continue;
    if(cell?.f!==undefined||cell?.F!==undefined||cell?.t!=="s"||typeof cell.v!=="string"||norm(cell.v)!==norm(owner))continue;
    if(matches.length>=20)return {...result,sheet,owner,period,status:"ambiguous",matchCells:[]};
    matches.push(address);
  }
  return {...result,sheet,owner,period,matchCells:matches,truncated,hiddenRowsOrColumns,
    status:matches.length===1&&!truncated?"exact-owner-cue":matches.length>1?"ambiguous":truncated?"partial":"owner-unconfirmed"};
}

function reviewWorkbook(payload,readWorkbook=(bytes,opts)=>require("xlsx").read(bytes,opts)){
  if(!payload||typeof payload!=="object"||Array.isArray(payload)||Object.keys(payload).some(k=>!["fileData","sheet","owner","period"].includes(k))||
     typeof payload.fileData!=="string"||payload.fileData.length>Math.ceil(MAX_BYTES/3)*4||
     !/^[A-Za-z0-9+/]+={0,2}$/.test(payload.fileData))throw invalid();
  if(payload.sheet!==undefined&&(typeof payload.sheet!=="string"||!payload.sheet||payload.sheet.length>31||!OWNERS.includes(payload.owner)||
     !/^20\d\d-(0[1-9]|1[0-2])$/.test(payload.period||"")))throw invalid();
  if(payload.sheet===undefined&&(payload.owner!==undefined||payload.period!==undefined))throw invalid();
  const bytes=Buffer.from(payload.fileData,"base64");
  if(bytes.toString("base64")!==payload.fileData)throw invalid();
  validatePackage(bytes);
  const opts={type:"buffer",cellFormula:true,cellHTML:false,cellText:false,cellDates:false,cellStyles:true,bookVBA:false,bookFiles:false,sheetRows:MAX_ROWS+1};
  if(payload.sheet)opts.sheets=payload.sheet;
  let wb;
  try{wb=readWorkbook(bytes,opts);}catch{throw invalid();}
  return {digest:crypto.createHash("sha256").update(bytes).digest("hex"),...scopeFromWorkbook(wb,payload)};
}

let busy=false;
async function reviewWorkbookIsolated(payload){
  if(busy)throw Object.assign(Error("Workbook review is busy."),{statusCode:429});
  busy=true;
  let worker;
  try{
    return await new Promise((resolve,reject)=>{
      let timer;
      function finish(fn,value){clearTimeout(timer);fn(value);}
      worker=new Worker(__filename,{workerData:payload,resourceLimits:{maxOldGenerationSizeMb:64,maxYoungGenerationSizeMb:16}});
      worker.once("message",m=>m?.ok===true?finish(resolve,m.result):finish(reject,invalid()));
      worker.once("error",()=>finish(reject,invalid()));
      worker.once("exit",()=>finish(reject,invalid()));
      timer=setTimeout(()=>finish(reject,invalid()),6000);
    });
  }finally{
    if(worker)await worker.terminate().catch(()=>{});
    busy=false;
  }
}

if(!isMainThread){
  try{parentPort.postMessage({ok:true,result:reviewWorkbook(workerData)});}
  catch{parentPort.postMessage({ok:false});}
}
module.exports={reviewWorkbook,reviewWorkbookIsolated,validatePackage,scopeFromWorkbook,periodCue,crc32,MAX_BYTES,OWNERS};
