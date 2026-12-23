"use strict";

const fs=require("node:fs"), path=require("node:path"), crypto=require("node:crypto");
const {authorizedReviewer}=require("./inboxOpportunityDiscoveryService");
const {buildWatchIndex,prospectiveReviewCandidate}=require("./portfolioCorrespondenceReviewService");

const RETENTION_DAYS=90, MAX_ROWS=500, MAX_OBSERVATIONS=5000;
const RETENTION_MS=RETENTION_DAYS*86400000;
const CONTENT_LIMIT=10*1024*1024;
const MAX_PAGE_MESSAGES=25;
const hash=value=>crypto.createHash("sha256").update(value).digest("hex");
const sourceKey=value=>hash("source\0"+value);
const contactKey=value=>hash("contact\0"+value);
const fail=(message="Portfolio correspondence review evidence unavailable.",statusCode=502)=>Object.assign(new Error(message),{statusCode});
const validHash=value=>typeof value==="string"&&/^[a-f0-9]{64}$/.test(value);
const validTime=value=>typeof value==="string"&&Number.isFinite(Date.parse(value));
const text=(value,max)=>typeof value==="string"&&value.length<=max&&!/[\x00-\x1f\x7f]/.test(value);
const owner=value=>["Beaman Ventures","Lee Beaman"].includes(value);
const sourceAddress=value=>typeof value==="string"&&value.length<=320&&/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(value)?value.toLowerCase():"";
const empty=()=>({version:1,entries:[],observations:[],capacityLimited:false});

// Only explicit review metadata may be read or written. Never preserve source
// bodies, attachment names/bytes, provider IDs, URLs, amounts or extracted facts.
function safeEntry(entry) {
  if(!validHash(entry?.key)||!validTime(entry.receivedDateTime)||!text(entry.subject,500)||!sourceAddress(entry.sender)||
     !Array.isArray(entry.candidates)||!entry.candidates.length||entry.candidates.length>20||
     !Number.isSafeInteger(entry.candidateCount)||entry.candidateCount<entry.candidates.length||
     !["decisionDocument","identityWarning","attachmentsTruncated"].every(k=>typeof entry[k]==="boolean"))
    throw fail();
  const candidates=entry.candidates.map(c=>{
    if(!text(c?.company,400)||!owner(c.entity)||!text(c.assetType,80)||!text(c.status,80)||
      !["current-saved","historical-saved","not-saved-for-position"].includes(c.contact)||typeof c.nameMatch!=="boolean")throw fail();
    return {company:c.company,entity:c.entity,assetType:c.assetType,status:c.status,contact:c.contact,nameMatch:c.nameMatch};
  });
  return {key:entry.key,receivedDateTime:entry.receivedDateTime,subject:entry.subject,sender:sourceAddress(entry.sender),
    candidates,candidateCount:entry.candidateCount,decisionDocument:entry.decisionDocument,
    identityWarning:entry.identityWarning,attachmentsTruncated:entry.attachmentsTruncated};
}
function safeState(value) {
  if(value?.version!==1||!Array.isArray(value.entries)||value.entries.length>MAX_ROWS||
    !Array.isArray(value.observations)||value.observations.length>MAX_OBSERVATIONS||typeof value.capacityLimited!=="boolean")throw fail();
  const entries=value.entries.map(safeEntry);
  const observations=value.observations.map(row=>{
    if(!validHash(row?.key)||!validTime(row.lastSeenAt))throw fail();
    return {key:row.key,lastSeenAt:row.lastSeenAt};
  });
  if(new Set(entries.map(r=>r.key)).size!==entries.length||new Set(observations.map(r=>r.key)).size!==observations.length)throw fail();
  return {version:1,entries,observations,capacityLimited:value.capacityLimited};
}

function watchedContacts(index) {
  const addresses=new Set(index.flatMap(row=>[...row.current,...row.older]));
  if(addresses.size>MAX_OBSERVATIONS)throw fail("Saved contact index exceeds the review limit.");
  return new Map([...addresses].map(email=>[email,contactKey(email)]));
}
function retained(state,watched,now){
  const min=now.getTime()-RETENTION_MS;
  const keys=new Set(watched.values());
  return {...state,entries:state.entries.filter(row=>Date.parse(row.receivedDateTime)>=min),
    observations:state.observations.filter(row=>keys.has(row.key)&&Date.parse(row.lastSeenAt)>=min)};
}
function descendingDate(left,right){
  return Date.parse(right.receivedDateTime)-Date.parse(left.receivedDateTime)||left.key.localeCompare(right.key);
}

function createPortfolioCorrespondenceEvidenceStore({file,now=()=>new Date(),fsImpl=fs}={}) {
  if(typeof file!=="string"||!file)throw fail();
  function read(){
    try{
      const stat=fsImpl.statSync(file);
      if(!stat.isFile()||stat.size>CONTENT_LIMIT)throw fail();
      return safeState(JSON.parse(fsImpl.readFileSync(file,"utf8")));
    }catch(error){
      if(error?.code==="ENOENT")return empty();
      throw fail();
    }
  }
  function write(state){
    const valid=safeState(state);
    const encoded=JSON.stringify(valid,null,2)+"\n";
    if(Buffer.byteLength(encoded)>CONTENT_LIMIT)throw fail();
    const temp=file+"."+process.pid+"."+crypto.randomUUID()+".tmp";
    try{
      fsImpl.mkdirSync(path.dirname(file),{recursive:true});
      fsImpl.writeFileSync(temp,encoded,{encoding:"utf8",mode:0o600,flag:"wx"});
      fsImpl.renameSync(temp,file);
    }catch(error){
      try{fsImpl.unlinkSync(temp);}catch{}
      throw fail();
    }
  }

  // The scheduler holds the existing persistent polling lease and shared
  // coordinator. No async gap between reading and replacing private state.
  // A crash after evidence persistence but before cursor advancement is safe:
  // retained source hashes deduplicate replay and contact timestamps are max.
  function recordPage({messages,index,houseDomains=[]}){
    const clock=now();
    const watched=watchedContacts(index), state=retained(read(),watched,clock);
    const entries=new Map(state.entries.map(row=>[row.key,row]));
    const observations=new Map(state.observations.map(row=>[row.key,row]));
    const inserted=new Set();
    for(const message of messages){
      const stamp=Date.parse(message.receivedDateTime);
      if(stamp<clock.getTime()-RETENTION_MS)continue;
      const sender=sourceAddress(message.sender), key=watched.get(sender);
      if(key&&(!observations.has(key)||stamp>Date.parse(observations.get(key).lastSeenAt))){
        observations.set(key,{key,lastSeenAt:new Date(stamp).toISOString()});
      }
      const digest=sourceKey(message.internetMessageId);
      if(entries.has(digest))continue;
      const candidate=prospectiveReviewCandidate(message,index,{houseDomains});
      if(!candidate)continue;
      entries.set(digest,safeEntry({key:digest,...candidate}));inserted.add(digest);
    }
    const sorted=[...entries.values()].sort(descendingDate);
    const limited=sorted.slice(0,MAX_ROWS);
    const final={version:1,entries:limited,observations:[...observations.values()].sort((a,b)=>a.key.localeCompare(b.key)),
      capacityLimited:state.capacityLimited||sorted.length>MAX_ROWS};
    write(final);
    return {newReviewRows:limited.filter(row=>inserted.has(row.key)).length};
  }
  function snapshot({index}){
    const watched=watchedContacts(index), state=retained(read(),watched,now());
    const observed=new Map(state.observations.map(row=>[row.key,row.lastSeenAt]));
    const contact=email=>({email,lastSeenAt:observed.get(watched.get(email))||""});
    const contacts=index.map(row=>({company:row.company,entity:row.entity,assetType:row.assetType,status:row.status,
      current:[...row.current].sort().map(contact),historical:[...row.older].sort().map(contact)}));
    return {retentionDays:RETENTION_DAYS,maxReviewRows:MAX_ROWS,capacityLimited:state.capacityLimited,
      rows:state.entries.sort(descendingDate).map(({key,...row})=>row),contacts,
      retainedCount:state.entries.length,uniqueSavedContacts:watched.size,
      observedSavedContacts:[...watched.values()].filter(key=>observed.has(key)).length,
      missingCurrentContact:contacts.filter(row=>!row.current.length).length};
  }
  return Object.freeze({recordPage,snapshot});
}

function createScheduledPortfolioCorrespondence({fetchPage,readInvestments,normalizeEntity,houseDomains="",evidenceStore,now=()=>new Date()}){
  const domains=String(houseDomains||"").split(/[,;\s]+/).map(x=>x.trim().toLowerCase()).filter(Boolean);
  const index=()=>buildWatchIndex(readInvestments(),{normalizeEntity});
  function authorize(user){if(!authorizedReviewer(user))throw fail("Individual reviewer access required.",403);}
  async function scan({user,since,continuationCursor}={}){
    authorize(user);
    const sinceAt=Date.parse(since);
    if(!Number.isFinite(sinceAt))throw fail("Valid monitoring checkpoint required.",400);
    const holdings=index();
    let page;
    try{page=await fetchPage({since,continuationCursor});}catch{throw fail("Business Inbox correspondence page unavailable.");}
    if(!Array.isArray(page?.messages)||page.messages.length>MAX_PAGE_MESSAGES||
      !Number.isSafeInteger(page.scannedMessages)||page.scannedMessages<page.messages.length||page.scannedMessages>MAX_PAGE_MESSAGES)
      throw fail("Business Inbox correspondence page unavailable.");
    const upper=now().getTime()+5*60000;
    const seen=new Set(),messages=[];
    for(const message of page.messages){
      const at=Date.parse(message?.receivedDateTime);
      if(!text(message?.id,500)||!message.id||!text(message.internetMessageId,500)||!message.internetMessageId||
        !Number.isFinite(at)||at<sinceAt||at>upper)throw fail("Business Inbox correspondence source outside checkpoint.");
      if(seen.has(message.internetMessageId))continue;
      seen.add(message.internetMessageId);messages.push(message);
    }
    const next=page.continuationCursor||"";
    if(typeof next!=="string"||next.length>8000||(next&&next===continuationCursor))throw fail("Business Inbox correspondence cursor unavailable.");
    const result=evidenceStore.recordPage({messages,index:holdings,houseDomains:domains});
    return {checked:page.scannedMessages,processed:result.newReviewRows,skipped:page.scannedMessages-result.newReviewRows,
      failed:0,proposalsCreated:0,continuationCursor:next};
  }
  function snapshot(user){authorize(user);return evidenceStore.snapshot({index:index()});}
  return Object.freeze({scan,snapshot});
}

module.exports={createPortfolioCorrespondenceEvidenceStore,createScheduledPortfolioCorrespondence,RETENTION_DAYS,MAX_ROWS};
