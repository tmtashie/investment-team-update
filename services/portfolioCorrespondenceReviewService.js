"use strict";

const { historicalPreviewWindow, htmlToText } = require("./aiEmailIntakeService");
const { authorizedReviewer, candidateCue, senderIdentityWarning, sourceAlreadyReviewed, SOURCE_TYPE } = require("./inboxOpportunityDiscoveryService");
const { bvDecisionDocumentSource } = require("../public/aiUpdateSafety");

const OWNERS = new Set(["Beaman Ventures", "Lee Beaman"]);
const NON_NAME_ASSETS = new Set(["Public Stock", "Cash", "Bond / Fixed Income"]);
const MAX_PAGES = 4;
const MAX_PAGE_MESSAGES = 25;
const clean = (value, limit = 500) => typeof value === "string" ? value.replace(/[\x00-\x1f\x7f]+/g, " ").replace(/\s+/g, " ").trim().slice(0, limit) : "";
const literal = (value, limit = 500) => clean(value, limit).toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const address = value => {
  const result = typeof value === "string" ? value.trim().toLowerCase() : "";
  return result.length <= 320 && /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(result) ? result : "";
};
// A saved field may contain more than one address. Accept only individually
// well-formed addresses, not display names, substrings or matching domains.
function savedAddresses(value) {
  return [...new Set((typeof value === "string" ? value.split(/[,;\r\n]+/) : []).map(address).filter(Boolean))].sort();
}
const rejected = (message, statusCode = 502) => Object.assign(new Error(message), {statusCode});

function buildWatchIndex(investments, {normalizeEntity = x => x} = {}) {
  if (!Array.isArray(investments) || investments.length > 5000) throw rejected("Saved investment index unavailable.");
  const groups = new Map();
  for (const row of investments) {
    const entity = normalizeEntity(row?.entity);
    const company = clean(row?.company, 400);
    const assetType = clean(row?.assetType, 80);
    if (!OWNERS.has(entity) || !company || row.isWatchlistOnly) continue;
    if (!row.id || !Number.isFinite(Date.parse(row.createdAt))) throw rejected("Saved investment chronology unavailable.");
    // Do not collapse siblings across owner or asset classification. Prior rows
    // provide historical contact evidence; never transfer identity or authority.
    const key = JSON.stringify([entity, company.toLowerCase(), assetType]);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push({...row, company, entity, assetType});
  }
  if (groups.size > 1000) throw rejected("Saved investment index exceeds the review limit.");
  return [...groups.values()].map(rows => {
    rows.sort((a, b) => Date.parse(b.createdAt) - Date.parse(a.createdAt));
    const latest = rows[0];
    const latestTime = Date.parse(latest.createdAt);
    const currentRows = rows.filter(row => Date.parse(row.createdAt)===latestTime);
    const current = new Set(currentRows.flatMap(row=>savedAddresses(row.contactEmail)));
    const older = new Set(rows.filter(row=>Date.parse(row.createdAt)<latestTime).flatMap(row => savedAddresses(row.contactEmail)).filter(a => !current.has(a)));
    const aliases = currentRows.flatMap(row=>Array.isArray(row.investmentAliases) ? row.investmentAliases : []);
    const names = NON_NAME_ASSETS.has(latest.assetType) ? [] : [...new Set([latest.company, ...aliases].map(x => literal(x)).filter(Boolean))];
    return { company:latest.company, entity:latest.entity, assetType:latest.assetType, status:clean(latest.status,80), current, older, names };
  });
}

const materialCue = /\b(?:quarterly|annual|monthly|investor|shareholder|member update|fund update|portfolio update|financial statements?|valuation|capital call|distribution|report|k 1|consent|subscription|operating agreement|investor portal|board meeting|capital raise|financial results|investment)\b/i;
const digestSubject = /\b(?:bv intelligence|chief of staff brief(?:ing)?|(?:morning|evening) executive brief(?:ing)?|(?:daily|weekly) (?:investment |portfolio |intelligence )?(?:brief(?:ing)?|summary|digest)|automated report|delivery failure|undeliverable|out of office|newsletter|market commentary|market outlook)\b/i;
const generic = new Set(["fund", "capital", "investments", "investment", "gold", "cash", "stock", "holdings", "real estate"]);
const hasName = (value, name) => (" "+value+" ").includes(" "+name+" ");

function nameEvidence(name, subject, attachments, body) {
  if (generic.has(name)) return false;
  // Very short company names may be genuine, but are useful only in an
  // explicitly investment-related subject/attachment, not arbitrary prose.
  const specific = name.replace(/\s/g,"").length >= 5;
  if (hasName(subject,name) && (specific || materialCue.test(subject))) return true;
  if (attachments.some(text=>hasName(text,name) && (specific || materialCue.test(text)))) return true;
  if (!specific || !body) return false;
  // Body-only name discovery needs nearby investment/report context. These
  // cues may occur in forwarded or quoted text: they never authenticate it.
  const padded=" "+body+" ", needle=" "+name+" ";
  for(let start=padded.indexOf(needle);start!==-1;start=padded.indexOf(needle,start+needle.length)){
    if(materialCue.test(padded.slice(Math.max(0,start-160),start+needle.length+160))) return true;
  }
  return false;
}

function classifyCorrespondence(message, index, {houseDomains = []} = {}) {
  const sender = address(message?.sender);
  if (!sender) return null;
  const subject = clean(message.subject);
  if (digestSubject.test(subject) || /^(?:mailer-daemon|postmaster)@/.test(sender)) return null;
  const normalizedSubject = literal(subject);
  const attachments = Array.isArray(message.attachments) ? message.attachments.slice(0,20).map(a=>literal(a?.name)) : [];
  const raw = String(message.body || "").slice(0,60000);
  const plain = String(message.bodyContentType||"").toLowerCase()==="html" ? htmlToText(raw) : raw;
  const normalizedBody = literal(plain,60000);
  const domain = sender.split("@")[1];
  const internal = houseDomains.some(d => domain === d || domain.endsWith("."+d));
  const candidates = [];
  for(const position of index){
    const currentContact=position.current.has(sender);
    const historicalContact=position.older.has(sender);
    const nameMatch=position.names.some(name=>nameEvidence(name,normalizedSubject,attachments,normalizedBody));
    // Internal senders frequently contact the office for unrelated matters.
    // Their exact saved-address observation is counted, but a review row also
    // needs a holding name or a material investment subject/attachment.
    if(!nameMatch && (!currentContact&&!historicalContact ||
      (internal && !materialCue.test(normalizedSubject) && !attachments.some(text=>materialCue.test(text))))) continue;
    candidates.push({company:position.company,entity:position.entity,assetType:position.assetType,status:position.status,
      contact:currentContact?"current-saved":historicalContact?"historical-saved":"not-saved-for-position",nameMatch});
  }
  if(!candidates.length)return null;
  return {subject:subject||"(No subject)",sender,receivedDateTime:new Date(message.receivedDateTime).toISOString(),
    candidates:candidates.slice(0,20),candidateCount:candidates.length,
    decisionDocument:bvDecisionDocumentSource(message),identityWarning:senderIdentityWarning([subject,plain,message.bodyPreview].join(" ")),attachmentsTruncated:message.attachmentsTruncated===true};
}

// The continuous monitor deliberately stays narrower than an explicitly
// invoked historical preview. A generic contact-only email is observed, but
// it is not retained as investment correspondence without additional cues.
function prospectiveReviewCandidate(message,index,options) {
  const row=classifyCorrespondence(message,index,options);
  if(!row)return null;
  const subject=literal(message.subject);
  const attachments=Array.isArray(message.attachments)?message.attachments.slice(0,20).map(a=>literal(a?.name)):[];
  return row.candidates.some(c=>c.nameMatch)||materialCue.test(subject)||attachments.some(text=>materialCue.test(text))?row:null;
}

// A different source can describe a previously reviewed investment. Keep
// this independent from source-level deduplication and never decide that
// the legal vehicle, allocation or owner is the same. Title-only evidence
// is deliberately bounded; no bodies, IDs, or financial fields leave this
// read-only preview. Short names require the same literal sender as well.
const vagueOpportunityName=/^(?:new|potential|private|investment|opportunity|deal|fund|project|follow up|introduction|unmatched|unidentified|unknown|test)(?: (?:new|potential|private|investment|opportunity|deal|fund|project|follow up|introduction|unmatched|unidentified|unknown|test))*$/;
const stripReply=value=>literal(clean(value).replace(/^(?:(?:re|fw|fwd)\s*:\s*)+/i,""));
function buildProposalCueIndex(prior) {
  const seen=new Set(),result=[];
  for(const proposal of prior){
    if(proposal?.proposalType!=="new-deal"||!proposal.id||seen.has(proposal.id)||
      !["pending","approved","rejected","superseded","dismissed"].includes(proposal.status)||
      bvDecisionDocumentSource(proposal)) continue;
    seen.add(proposal.id);
    const company=clean(proposal.dealData?.companyName?.value||proposal.dealData?.companyName,160);
    const title=company||clean(proposal.opportunityName,160);
    const name=stripReply(title);
    if(name.replace(/ /g,"").length<4||generic.has(name)||vagueOpportunityName.test(name))continue;
    result.push({title,name,status:proposal.status,sender:address(proposal.sender),sourceTitleOnly:proposal.sourceType===SOURCE_TYPE&&!company});
  }
  return result;
}
function relatedProposalTitleCues(message,index){
  const subject=stripReply(message.subject),sender=address(message.sender);
  if(!subject)return [];
  const matches=[];
  for(const item of index){
    const sameSender=Boolean(sender&&sender===item.sender);
    if(item.sourceTitleOnly?subject!==item.name:!hasName(subject,item.name))continue;
    if(item.name.replace(/ /g,"").length<5&&!sameSender)continue;
    matches.push({title:item.title,status:item.status,sameSender});
  }
  return matches;
}

function createPortfolioCorrespondencePreview({fetchPage,readInvestments,readProposals,messageDedupeKey,normalizeEntity,houseDomains=""}) {
  const domains=String(houseDomains||"").split(/[,;\s]+/).map(x=>x.trim().toLowerCase()).filter(Boolean);
  return async function preview({user,fromDate,throughDate,now=new Date()}={}) {
    if (!authorizedReviewer(user)) throw rejected("Individual reviewer access required.",403);
    const window=historicalPreviewWindow(fromDate,throughDate,now);
    const index=buildWatchIndex(readInvestments(),{normalizeEntity});
    // This read is independent of the scheduled discovery checkpoint. A missing
    // source snapshot must not label previously processed deals as unreviewed.
    const prior=readProposals();
    if(!Array.isArray(prior))throw rejected("Opportunity source review snapshot unavailable.");
    const proposalCueIndex=buildProposalCueIndex(prior);
    const observed=new Map(),seen=new Set(),cursors=new Set(),rows=[],opportunityRows=[],discoverySources=[];
    const start=Date.parse(window.since),end=Date.parse(window.until);
    let scanned=0,duplicateCount=0,next="",pages=0;
    do {
      const page=await fetchPage({since:window.since,until:window.until,continuationCursor:next});
      pages++;
      if(!Array.isArray(page?.messages)||page.messages.length>MAX_PAGE_MESSAGES||
        !Number.isSafeInteger(page.scannedMessages)||page.scannedMessages<page.messages.length||page.scannedMessages>MAX_PAGE_MESSAGES)
        throw rejected("Inbox correspondence page unavailable.");
      scanned+=page.scannedMessages;
      for(const message of page.messages){
        const at=Date.parse(message?.receivedDateTime);
        if(!message?.id||!message.internetMessageId||!Number.isFinite(at)||at<start||at>=end)
          throw rejected("Inbox source is outside the selected date window.");
        if(seen.has(message.internetMessageId)){duplicateCount++;continue;}
        seen.add(message.internetMessageId);
        const sender=address(message.sender);
        if(sender)observed.set(sender,(observed.get(sender)||0)+1);
        const row=classifyCorrespondence(message,index,{houseDomains:domains});
        if(row)rows.push(row);
        const cue=candidateCue(message);
        if(cue){
          const key=messageDedupeKey(message);
          if(typeof key!=="string"||!key)throw rejected("Opportunity source identity unavailable.");
          // Check all saved proposal statuses and all intake routes, then check
          // repeated discovery thread/title sources within this preview only.
          const priorSource=sourceAlreadyReviewed(message,key,prior);
          const repeatedSource=sourceAlreadyReviewed(message,key,discoverySources);
          discoverySources.push({sourceType:SOURCE_TYPE,sourceMessageKey:key,sender:message.sender,
            subject:message.subject,extractedData:{source:{graphMessageId:message.id,
              internetMessageId:message.internetMessageId,conversationId:message.conversationId}}});
          const related=relatedProposalTitleCues(message,proposalCueIndex);
          opportunityRows.push({subject:clean(message.subject)||"(No subject)",sender:address(message.sender),
            receivedDateTime:new Date(message.receivedDateTime).toISOString(),cue,
            sourceReview:priorSource?"prior-source":repeatedSource?"repeated-in-preview":"no-recorded-source-proposal",
            possibleHoldingCount:row?.candidateCount||0,possibleHoldings:row?.candidates||[],
            relatedProposalCount:related.length,relatedProposals:related.slice(0,12),attachmentsTruncated:message.attachmentsTruncated===true});
        }
      }
      next=page.continuationCursor||"";
      if(next && (typeof next!=="string" || cursors.has(next)))throw rejected("Inbox continuation unavailable.");
      if(next)cursors.add(next);
    }while(next && pages<MAX_PAGES);
    const contacts=index.map(position=>({
      company:position.company,entity:position.entity,assetType:position.assetType,status:position.status,
      current:[...position.current].sort().map(email=>({email,observed:observed.get(email)||0})),
      historical:[...position.older].sort().map(email=>({email,observed:observed.get(email)||0}))
    }));
    const saved=new Set(contacts.flatMap(row=>[...row.current,...row.historical].map(contact=>contact.email)));
    return {window:{fromDate:window.fromDate,throughDate:window.throughDate},scanned,pages,partial:Boolean(next),
      distinctMessages:seen.size,duplicateCount,matched:rows.length,
      missingCurrentContact:contacts.filter(row=>!row.current.length).length,uniqueSavedContacts:saved.size,
      observedSavedContacts:[...saved].filter(email=>observed.has(email)).length,
      rows,contacts,opportunityRows,
      opportunityCounts:{total:opportunityRows.length,
        unreviewed:opportunityRows.filter(r=>r.sourceReview==="no-recorded-source-proposal").length,
        priorSource:opportunityRows.filter(r=>r.sourceReview==="prior-source").length,
        repeated:opportunityRows.filter(r=>r.sourceReview==="repeated-in-preview").length}};
  };
}
module.exports={buildWatchIndex,savedAddresses,classifyCorrespondence,prospectiveReviewCandidate,createPortfolioCorrespondencePreview};
