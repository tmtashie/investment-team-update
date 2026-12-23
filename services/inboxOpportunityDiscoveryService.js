"use strict";

const crypto=require("node:crypto");
const {normalizeEmailBody,htmlToText}=require("./aiEmailIntakeService");
const {bvDecisionDocumentSource}=require("../public/aiUpdateSafety");

const SOURCE_TYPE="Inbox opportunity discovery";
const BUSINESS_MAILBOX="tyler@beamanventures.com";
const authorizedReviewer=user=>user?.role==="master-editor" && String(user.email||"").toLowerCase()===BUSINESS_MAILBOX;
const isDiscovery=p=>p?.sourceType===SOURCE_TYPE;
const email=value=>String(value||"").trim().toLowerCase();
const validEmail=value=>/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email(value));
const clean=(v,n=300)=>String(v||"").replace(/[\x00-\x1f\x7f]+/g," ").replace(/\s+/g," ").trim().slice(0,n);
const normalized=v=>clean(v,500).toLowerCase().replace(/[^a-z0-9]+/g," ").trim();
const hash=v=>crypto.createHash("sha256").update(v).digest("hex");
const titleCue=/\b(?:investment opportunit(?:y|ies)|co[- ]?investment|invitation to invest|private placement|fund (?:launch|offering|raise)|fundrais(?:e|ing) opportunity|investment (?:deck|teaser|offering|solicitation)|investor (?:deck|teaser)|acquisition opportunity|deal opportunity|capital raise|seed round|series [a-e] round|bridge round|new fund|offering memorandum|pitch deck|seeking investors)\b/i;
const currentCue=/\b(?:we(?: are|['’]re) raising|we are seeking investors|seeking (?:new |additional )?investors|looking for (?:new |additional )?investors|(?:invitation to invest|opportunity to invest in)|(?:opening|launching|raising) (?:a |our |the )?(?:new |first |next )?(?:fund|round|offering)|(?:would you consider|are you interested in) investing|participat(?:e|ion) in (?:our |the |a )?(?:round|offering|fund)|(?:attached|sharing|sending) (?:our |the |a )?(?:investment|investor|pitch) deck)\b/i;
const introCue=/\b(?:introduc(?:e|ing) you to|connect you with|(?:wanted|would like) you to meet|intro(?:duction)? to)\b/i;
const investmentContext=/\b(?:invest(?:ment|or|ing|ors)|fundrais(?:e|ing)|capital raise|raising capital|private equity|venture capital|fund offering)\b/i;
const routineTitle=/\b(?:quarterly (?:report|update|letter)|annual (?:report|update|statement)|investor (?:update|letter|report)|capital (?:call|account statement)|distribution notice|tax (?:document|statement)|form k-?1|account statement|payment reminder|invoice|wire instructions|subscription agreement|signature request|employment opportunity|job opportunity|charity|donation|fundraiser|newsletter|webinar|unsubscribe)\b/i;
const identityWarningCue=/\b(?:potential impersonation|sender(?:'|’)?s identity could not be verified|someone may be impersonating the sender|(?:warning|alert)\s*[:\-]?\s*(?:possible|potential|suspected)\s+(?:email\s+|sender\s+)?(?:forgery|spoofing))\b/i;
const senderIdentityWarning=value=>identityWarningCue.test(String(value||""));
const suspicious=/\b(?:verify your (?:password|account)|gift cards?|guaranteed (?:profit|return)|urgent wire transfer)\b/i;
// A resume or hiring introduction is not a deal merely because it mentions an
// investment manager. Keep ordinary verbs such as "the round will resume."
const recruitmentTitle=/(?:\b(?:resume|résumé|curriculum vitae)\s*$|\b(?:candidate|attached|updated|my|his|her)\s+(?:resume|résumé)(?:\s|$)|\b(?:resume|résumé)\s+(?:for|of)\b|\b(?:job|employment|career)\s+(?:candidate|application|opportunity)\b)/i;
const resumeVerb=/\b(?:will|to|may|can|shall|could|should|would|must|might)\s+resume\s*$/i;

function candidateCue(message) {
  const subject=clean(message?.subject,500);
  if (!subject || !validEmail(message?.sender) || bvDecisionDocumentSource(message)) return null;
  // Do not re-ingest the agent's own daily digest or mailbox infrastructure.
  if (/\b(?:BV Intelligence|chief of staff brief(?:ing)?|(?:morning|evening) executive brief(?:ing)?|morning action brief|evening tomorrow brief|investment intelligence brief|(?:daily|weekly) (?:investment |portfolio |intelligence )?(?:brief(?:ing)?|summary|digest)|automated report|delivery failure|undeliverable|out of office)\b/i.test(subject) ||
      /^(?:mailer-daemon|postmaster)@/i.test(message.sender)) return null;
  const raw=String(message.body||"").slice(0,60000);
  const plain=message.bodyContentType==="html" ? htmlToText(raw):raw;
  const sourceText=[subject,plain,message.bodyPreview].join(" ");
  if (senderIdentityWarning(sourceText) || suspicious.test(sourceText)) return null;
  if (recruitmentTitle.test(subject) && !resumeVerb.test(subject)) return null;
  // HTML quote containers and plain quoted reply text cannot create leads.
  const current=normalizeEmailBody({...message,body:raw.split(/<blockquote\b|<[^>]*\b(?:divRplyFwdMsg|gmail_quote)\b/i)[0],bodyPreview:""})
    .split(/\n\s*(?:Begin forwarded message:|-{2,}\s*Forwarded message|>)/i)[0];
  const reply=/^\s*re\s*:/i.test(subject);
  const forward=/^\s*(?:fw|fwd)\s*:/i.test(subject);
  if (routineTitle.test(subject) && !currentCue.test(current)) return null;
  if (/\b(?:charity|charitable|donation|school fundraiser|campaign contribution|job opportunity|employment opportunity|payroll|wire instructions|capital call|distribution notice)\b/i.test(subject)) return null;
  const attachmentCue=Array.isArray(message.attachments)&&message.attachments.some(a=>titleCue.test(clean(a?.name,500).replace(/[_-]+/g," ")));
  // Research and marketing newsletters may contain offering language or quotes.
  // Require an explicit offering title, not language borrowed from their body.
  const researchTitle=/\b(?:family office insider|what should investors watch|market (?:outlook|commentary|insights|recap)|key themes|investment outlook|market perspectives|economic outlook)\b/i;
  if (researchTitle.test(subject) && !titleCue.test(subject) && !attachmentCue) return null;
  // Distinguish specific credit offerings from routine loan servicing, generic
  // credit-market research or a request for a personal/business loan.
  const creditOfferTitle=/\b(?:private credit|credit|direct lending|debt financing)\s+opportunit(?:y|ies)\s+(?:to share|for (?:your )?(?:review|consideration|investment))\b/i;
  const creditOfferContext=/\b(?:bringing (?:it|them|this|these|[^.!?\n]{1,80}) to market|(?:opportunity|invitation) to invest in|(?:investor|investment) (?:deck|teaser|offering)|seeking (?:new |additional )?investors)\b/i;
  // Actual financing invitations sometimes present terms and a participation
  // question without saying "investment opportunity." Require independent
  // current-message signals; a balance, loan request, or quoted term sheet
  // alone is never enough.
  const syndicatedDebtOffer=/\b(?:we(?: are|['’]re) (?:putting|arranging|offering|syndicating)|our (?:syndicated|senior secured))\b/i.test(current) &&
    /\b(?:syndicated|loan syndicate|senior secured (?:note|loan))\b/i.test(current) &&
    /\b(?:interest|yield|coupon)\b/i.test(current) &&
    /\b(?:principal|collateral|term sheet|maturity)\b/i.test(current) &&
    /\b(?:is this something (?:you|you['’]d|you would)|would you (?:consider|participate|be interested)|what size would you|would you like to participate)\b/i.test(current);
  // Distinguish draft documents for an explicitly contemplated new deal or
  // allocation from routine fund notices, signed documents and wire requests.
  const draftSubscriptionOffer=!reply&&!forward&&
    /\b(?:sub docs|subscription (?:docs|documents|package))\b/i.test(subject)&&
    /\bsoft[- ]circl(?:ed|ing)\b/i.test(current)&&
    /\bdraft subscription (?:docs|documents|package)\b/i.test(current)&&
    /\b(?:closing (?:the week of|on|by|in)|we (?:are|will be) closing|capital received by)\b/i.test(current);
  const allocationOffer=!reply&&!forward&&
    /\b(?:bridge|priced|seed|series [a-e]|funding|financing) round\b/i.test(current)&&
    /\b(?:allocation (?:remains|left|available)|remaining allocation)\b/i.test(current)&&
    /\b(?:closes|closing|deadline)\b/i.test(current)&&
    /\b(?:is that an amount (?:you|y['’]all) (?:would |['’]d )?(?:like to take|consider)|would (?:you|y['’]all) (?:be interested|consider|like to participate)|should (?:i|we) put (?:you|y['’]all) down for)\b/i.test(current);
  const bridgeTitle=/\b(?:bridge loan|bridge financing|bridge credit)\b/i;
  const creditService=/\b(?:loan (?:application|payment|servicing|statement|balance|renewal)|mortgage|refinance|payoff|payment due|rate quote|credit card|loan request|request for (?:a )?(?:bridge (?:loan|financing|credit)|loan))\b/i;
  const creditCue=!reply&&!routineTitle.test(subject)&&!researchTitle.test(subject)&&!creditService.test(subject)&&
    (creditOfferTitle.test(subject) || (bridgeTitle.test(subject)&&(creditOfferContext.test(current)||(!forward&&syndicatedDebtOffer))));
  const direct=currentCue.test(current);
  const introduction=introCue.test(current)&&investmentContext.test(current);
  // Explicit forwarded offering titles may be queued as unverified sources,
  // never as authenticated original sender evidence. Reply-only titles cannot.
  if (direct) return "Direct investment-offer language";
  if (introduction) return "Investment-related introduction";
  if (creditCue) return "Specific credit offering — verify original";
  if (draftSubscriptionOffer) return "Draft subscription package for contemplated deal — verify original";
  if (allocationOffer) return "Specific financing allocation — verify original";
  if(attachmentCue&&!routineTitle.test(subject))return "Potential offering attachment title — verify original";
  if (!reply && titleCue.test(subject) && !routineTitle.test(subject)) return forward?"Forwarded opportunity title — verify original":"Opportunity title — verify original";
  return null;
}

function exactContactMatches(message, investments) {
  if (!validEmail(message.sender)) return [];
  return investments.filter(r=>r?.id && validEmail(r.contactEmail) && email(r.contactEmail)===email(message.sender))
    .map(r=>({investmentId:r.id,investmentName:r.company,score:0})).sort((a,b)=>a.investmentId.localeCompare(b.investmentId));
}
function sourceAlreadyReviewed(message, key, proposals) {
  return proposals.some(p=>p.sourceMessageKey===key || (p.sourceMessageKeys||[]).includes(key) ||
    (Boolean(message.internetMessageId) && p.extractedData?.source?.internetMessageId===message.internetMessageId) ||
    (Boolean(message.id) && p.extractedData?.source?.graphMessageId===message.id) ||
    // Repeated same-sender/thread/title discovery copies, even when dismissed.
    (isDiscovery(p) && email(p.sender)===email(message.sender) &&
      normalized(p.subject)===normalized(message.subject) && message.conversationId &&
      p.extractedData?.source?.conversationId===message.conversationId));
}

function createInboxOpportunityDiscovery({fetchPage,readInvestments,readProposals,saveProposal,messageDedupeKey}) {
  return async function scan({user,since,continuationCursor}) {
    if (!authorizedReviewer(user)) throw Error("Inbox opportunity discovery requires the authorized individual reviewer.");
    const page=await fetchPage({since,continuationCursor});
    if (!Array.isArray(page?.messages) || page.messages.length>25) throw Error("Inbox discovery page unavailable.");
    const investments=readInvestments();
    let proposals=readProposals();
    if (!Array.isArray(investments)||!Array.isArray(proposals)) throw Error("Saved contact or proposal snapshot unavailable.");
    let processed=0,skipped=0;
    for (const message of page.messages) {
      const key=messageDedupeKey(message);
      const cue=candidateCue(message);
      if (!key || !cue || sourceAlreadyReviewed(message,key,proposals)) {skipped++;continue;}
      const candidates=exactContactMatches(message,investments);
      const reason=candidates.length
        ? "Sender matches a saved investment contact. Verify whether this is a distinct offering; no ownership or existing match is inferred."
        : "No exact saved investment-contact match. Verify the original sender, legal offering and duplicates.";
      const subject=clean(message.subject,500);
      const summary=cue+". Unverified candidate only; open the original business email before review. Attachment contents, financial terms, owner and contact authenticity are not verified.";
      const proposal={
        proposalType:"new-deal",sourceType:SOURCE_TYPE,sourceIdentifier:"Business Inbox opportunity candidate",
        sourceDate:message.receivedDateTime,sender:email(message.sender),subject,
        summary,confidenceScore:0,matchReason:reason,
        extractedData:{source:{graphMessageId:message.id,internetMessageId:message.internetMessageId,conversationId:message.conversationId||""},discovery:{cue,savedContactMatches:candidates.length}},
        // The subject is a display label only. Reviewer must enter the legal deal name.
        opportunityName:subject,opportunityId:"inbox-discovery-"+hash(key).slice(0,24),
        sourceMessageKey:key,sourceMessageKeys:[key],
        dealData:{dealSummary:{value:summary,evidenceStatus:"unresolved"}},matchResult:{status:"ambiguous",reason,candidates},
        proposedEntity:"Beaman Ventures",entityConfirmed:false,noExistingMatchConfirmed:false,amountConfirmed:false,
        proposedChanges:[],documents:[],status:"pending"
      };
      // Re-read before save, including every proposal status and both intake routes.
      proposals=readProposals();
      if (sourceAlreadyReviewed(message,key,proposals)) {skipped++;continue;}
      const saved=saveProposal(proposal);
      if (!saved?.id || !isDiscovery(saved) || saved.status!=="pending") throw Error("Inbox opportunity candidate could not be staged safely.");
      proposals.push(saved);processed++;
    }
    return {checked:page.messages.length,processed,skipped,failed:0,proposalsCreated:processed,continuationCursor:page.continuationCursor||""};
  };
}

// This audit measures saved contact evidence and routing, not authentication.
// Separate asset/custody/public reporting lanes need a different contact type.
function contactCredibilityAudit(senderAudit) {
  const rows=senderAudit.rows.filter(r=>r.reportingReviewLane==="private-report-review").map(r=>{
    let status,reason;
    if (!r.contactEmail) {status="missing";reason="No valid direct saved email";}
    else if (r.internalContact) {status="verify";reason="Internal contact; identify the direct reporting contact";}
    else if (r.consumerEmailContact) {status="verify";reason="Personal email; independently verify reporting role";}
    else if (r.contactPolicy==="shared-advisor" || r.contactPolicy?.endsWith("elsewhere")) {status="verify";reason="Shared advisor or contact scoped to another holding";}
    else if (r.status!=="approved-contact" || !["configured-route","report-review-only"].includes(r.routingStatus)) {status="verify";reason="Saved direct contact is not an approved exact reporting route";}
    else {status="configured";reason="Saved direct contact aligns with an approved route; authenticity not independently established";}
    return {company:r.company,entity:r.entity,status,reason};
  });
  return {total:rows.length,rows,counts:Object.fromEntries(["missing","verify","configured"].map(s=>[s,rows.filter(r=>r.status===s).length])),separateReviewCount:senderAudit.rows.length-rows.length};
}
module.exports={SOURCE_TYPE,BUSINESS_MAILBOX,authorizedReviewer,isDiscovery,candidateCue,senderIdentityWarning,exactContactMatches,sourceAlreadyReviewed,createInboxOpportunityDiscovery,contactCredibilityAudit};
