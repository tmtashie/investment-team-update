(function attachAiUpdateSafety(root) {
  function parseAiNumericValue(value) {
    const text = String(value || "").trim().toLowerCase();
    const match = text.match(/-?\$?\s*([0-9]+(?:,[0-9]{3})*(?:\.[0-9]+)?|[0-9]*\.[0-9]+)\s*(m|mm|b|bn|k|thousand|million|billion)?(?![a-z])/i);
    if (!match) {
      return null;
    }
    const base = Number(match[1].replace(/,/g, ""));
    if (!Number.isFinite(base)) {
      return null;
    }
    const suffix = String(match[2] || "").toLowerCase();
    const multiplier =
      suffix === "k" || suffix === "thousand"
        ? 1000
        : suffix === "m" || suffix === "mm" || suffix === "million"
          ? 1000000
          : suffix === "b" || suffix === "bn" || suffix === "billion"
            ? 1000000000
            : 1;
    return base * multiplier;
  }

  function compactText(value) {
    return String(value || "")
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "");
  }

  function getItemValue(item) {
    if (!item || typeof item !== "object") {
      return "";
    }
    if (item.proposedValue !== undefined) return item.proposedValue;
    if (item.proposed_value !== undefined) return item.proposed_value;
    if (item.value !== undefined) return item.value;
    if (item.summary !== undefined) return item.summary;
    return "";
  }

  function getItemField(item) {
    return String(
      item && (item.field || item.actionType || item.action_type || item.category || "")
    ).trim();
  }

  function dealClaimLabel(item) {
    if (!item || typeof item !== "object") return "";
    return String(item.semanticLabel || "").trim();
  }

  function formatDealClaimItem(item) {
    if (!item || typeof item !== "object") return String(item || "");
    const value = item.value === undefined || item.value === null ? "" : String(item.value).trim();
    const label = dealClaimLabel(item);
    if (!label || !value || compactText(value).startsWith(compactText(label))) return value;
    return `${label}: ${value}`;
  }

  function claimItems(proposal, field) {
    const claim = proposal && proposal.dealData && proposal.dealData[field];
    return Array.isArray(claim) ? claim : claim && typeof claim === "object" ? [claim] : [];
  }

  function claimValue(proposal, field) {
    const item = claimItems(proposal, field)[0];
    return String((item && (item.authoritativeValue || item.value)) || "").trim();
  }

  function fundraisingIsClosed(proposal) {
    return /\bfundraising\s+(?:is\s+)?closed\b/i.test(claimValue(proposal, "stage"));
  }

  function parseMillions(value) {
    const match = String(value || "").match(/\$?\s*([0-9]+(?:,[0-9]{3})*(?:\.[0-9]+)?)\s*(B|BN|BILLION|M|MM|MILLION|K|THOUSAND)?\b/i);
    if (!match) return null;
    const amount = Number(match[1].replace(/,/g, ""));
    if (!Number.isFinite(amount)) return null;
    const unit = String(match[2] || "").toLowerCase();
    if (["b", "bn", "billion"].includes(unit)) return amount * 1000;
    if (["k", "thousand"].includes(unit)) return amount / 1000;
    return amount;
  }

  function formatMillions(value) {
    return `$${value.toLocaleString("en-US", { maximumFractionDigits: 3 })}MM`;
  }

  function deriveHistoricalTargetDifference(proposal) {
    if (!fundraisingIsClosed(proposal)) return null;
    const targetClaim = claimItems(proposal, "targetFundSize")[0];
    const committedClaim = claimItems(proposal, "amountCommitted")[0];
    if (!isVerified(targetClaim) || !isVerified(committedClaim)) return null;
    const target = parseMillions(targetClaim.authoritativeValue || targetClaim.value);
    const committed = parseMillions(committedClaim.authoritativeValue || committedClaim.value);
    if (target === null || committed === null || target <= committed) return null;
    const value = formatMillions(Math.round((target - committed) * 1000) / 1000);
    return {
      value,
      authoritativeValue: value,
      evidenceStatus: "verified",
      sourceEvidence: [targetClaim.sourceEvidence, committedClaim.sourceEvidence].filter(Boolean).join(" | "),
      sourceLocation: "Derived from verified target and historical commitments",
      semanticMeaning: "historical-unfunded-target-difference",
      currentAvailability: false,
      derivedFrom: [
        { field: "targetFundSize", value: targetClaim.value, sourceEvidence: targetClaim.sourceEvidence },
        { field: "amountCommitted", value: committedClaim.value, sourceEvidence: committedClaim.sourceEvidence }
      ]
    };
  }

  function sourceSupportsNextStep(claim) {
    if (String((claim && claim.evidenceStatus) || "").toLowerCase() === "confirmed") return true;
    if (!isVerified(claim)) return false;
    const evidence = String((claim && claim.sourceEvidence) || "");
    const hasAction = /\b(review|evaluate|diligence|contact|follow[- ]?up|schedule|meet|meeting|call|decide|respond|request|send|provide|discuss|consider|introduc(?:e|tion))\b/i.test(evidence);
    const isDirected = /\b(beaman(?: ventures)?|tyler|lee|we|our|you|your|please|should|will|agreed|scheduled|available|happy to|let me know|can connect)\b/i.test(evidence);
    return hasAction && isDirected;
  }

  function normalizeClosedFundraisingNarrative(value, targetFundSize) {
    const text = String(value || "").trim();
    if (!text) return "";
    const target = String(targetFundSize || "").trim();
    let changed = false;
    let normalized = text.replace(
      /\b(?:is\s+)?(?:currently\s+)?(?:raising|seeking\s+to\s+raise|seeks\s+to\s+raise)\s+\$?\s*[0-9]+(?:,[0-9]{3})*(?:\.[0-9]+)?\s*(?:b|bn|billion|m|mm|million|k|thousand)?\b/gi,
      () => {
        changed = true;
        return target ? `has a target fund size of ${target}` : "has a stated target fund size";
      }
    );
    normalized = normalized
      .replace(/\bactive fundraising\b/gi, () => { changed = true; return "fundraising closed"; })
      .replace(/\bopen for new commitments\b/gi, () => { changed = true; return "closed to new commitments"; });
    if (changed && !/\bfundraising\s+(?:is\s+)?closed\b/i.test(normalized)) {
      normalized = `${normalized.replace(/[.\s]+$/, "")}. Fundraising is closed.`;
    }
    return normalized;
  }

  function getDisplayDealClaimItems(proposal, field) {
    let items = claimItems(proposal, field);
    if (["amountRemaining", "proposedCheckSize"].includes(field)) {
      items = items.filter((item) => ["verified", "confirmed"].includes(String((item && item.evidenceStatus) || "").toLowerCase()));
    }
    if (field === "historicalTargetDifference" && !items.some((item) => item && item.value)) {
      const derived = deriveHistoricalTargetDifference(proposal);
      items = derived ? [derived] : items;
    }
    if (field === "nextSteps") items = items.filter(sourceSupportsNextStep);
    if (!fundraisingIsClosed(proposal) || field === "stage") return items;
    const target = claimValue(proposal, "targetFundSize");
    return items.map((item) => {
      const value = normalizeClosedFundraisingNarrative(item && item.value, target);
      return value === String((item && item.value) || "")
        ? item
        : { ...item, value, authoritativeValue: isVerified(item) ? value : "" };
    });
  }

  function formatDealClaimValue(proposal, field) {
    return getDisplayDealClaimItems(proposal, field).map(formatDealClaimItem).filter(Boolean).join("\n");
  }

  function formatAiUpdateProposalSummary(proposal) {
    const dealSummary = proposal && proposal.proposalType === "new-deal"
      ? formatDealClaimValue(proposal, "dealSummary")
      : "";
    if (dealSummary) return dealSummary;
    const summary = String((proposal && proposal.summary) || "").trim();
    return fundraisingIsClosed(proposal)
      ? normalizeClosedFundraisingNarrative(summary, claimValue(proposal, "targetFundSize"))
      : summary;
  }

  function buildBvIntelligenceStatus(config = {}, run = undefined) {
    const monitoring = config.automaticMonitoring;
    let mode = "Status unavailable";
    if (monitoring && typeof monitoring.enabled === "boolean") {
      mode = monitoring.enabled
        ? (monitoring.configured ? "Automatic monitoring configured" : "Automatic monitoring needs attention")
        : (config.enabled && config.configured ? "Manual intake only" : "Email intake unavailable");
    }
    const scope = config.allowedSendersConfigured || config.allowedDomainsConfigured
      ? "Restricted sender scope" : "Sender restriction not confirmed";
    const status = run === undefined ? "Status not loaded" : !run ? "No recorded intake"
      : ({ running: "In progress", completed: "Completed", failed: "Failed", interrupted: "Interrupted" }[run.status] || "Unknown status");
    const kind = run?.kind === "recovery" ? "Single-source recovery" : run?.kind === "inbox-check" ? "Inbox check" : "Previous intake";
    const counts = {};
    for (const key of ["checked", "processed", "skipped", "failed", "proposalsCreated", "scannedMessages"]) {
      const value = run?.progress?.[key];
      counts[key] = Number.isSafeInteger(value) && value >= 0 ? value : null;
    }
    return { mode, scope, status, kind, counts, scanLimitReached: run?.progress?.scanLimitReached === true,
      timestamp: run?.finishedAt || run?.startedAt || "", recorded: Boolean(run) };
  }

  // Report the user's visible proposal queue, not portfolio-wide or mailbox coverage.
  // Use the review/creation timestamps rather than the source email's date.
  function buildBvDailyBrief(proposals, now = new Date()) {
    function centralDay(value) {
      if (!value) return "";
      const date = value instanceof Date ? value : new Date(value);
      if (!Number.isFinite(date.getTime())) return "";
      const parts = new Intl.DateTimeFormat("en-US", {timeZone:"America/Chicago",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(date);
      const p = Object.fromEntries(parts.map(item => [item.type,item.value]));
      return p.year + "-" + p.month + "-" + p.day;
    }
    const day = centralDay(now);
    const list = (Array.isArray(proposals) ? proposals : []).filter(Boolean);
    const pending = list.filter(item => item.status === "pending");
    const newPending = pending.filter(item => day && centralDay(item.createdAt) === day);
    const backlog = pending.filter(item => !newPending.includes(item));
    const approved = list.filter(item => item.status === "approved" && day && centralDay(item.reviewedAt) === day);
    const dismissedCount = list.filter(item => item.status === "rejected" && day && centralDay(item.reviewedAt) === day).length;
    const sortNewest = (items, key) => items.slice().sort((a,b) => (Date.parse(b[key]) || 0) - (Date.parse(a[key]) || 0));
    return {day, newPending:sortNewest(newPending,"createdAt"), backlog:sortNewest(backlog,"createdAt"), approved:sortNewest(approved,"reviewedAt"), dismissedCount};
  }

  // The 7 AM briefing must not lose activity after the previous morning's
  // cutoff simply because midnight passed. Keep the previous Central calendar
  // day's 07:00 cutoff through the snapshot; a delayed send can overlap the
  // following briefing by up to the delay. Do not infer times for date-only
  // legacy records or count future timestamps as newly recorded activity.
  function buildBvRecentProposalActivity(proposals, now = new Date()) {
    if (!(now instanceof Date) || !Number.isFinite(now.getTime())) return null;
    const day = reportCalendarDate(now.toISOString());
    if (!day) return null;
    const start = new Date(day+"T00:00:00Z");
    start.setUTCDate(start.getUTCDate()-1);
    const startDay = start.toISOString().slice(0,10);
    const hourFormatter = new Intl.DateTimeFormat("en-US",{timeZone:"America/Chicago",hour:"2-digit",hourCycle:"h23"});
    function inWindow(value) {
      if (typeof value!=="string" || !/^\d{4}-\d{2}-\d{2}T.+(?:Z|[+-]\d{2}:?\d{2})$/i.test(value)) return false;
      const date = new Date(value), recordedDay = reportCalendarDate(value);
      if (!recordedDay || !Number.isFinite(date.getTime()) || date.getTime()>now.getTime()) return false;
      if (recordedDay>startDay) return true;
      if (recordedDay!==startDay) return false;
      return Number(hourFormatter.formatToParts(date).find(part=>part.type==="hour")?.value)>=7;
    }
    const items = (Array.isArray(proposals) ? proposals : []).filter(Boolean);
    const pending = items.filter(item=>item.status==="pending");
    const newPending = pending.filter(item=>inWindow(item.createdAt));
    const otherPending = pending.filter(item=>!inWindow(item.createdAt));
    const approved = items.filter(item=>item.status==="approved" && inWindow(item.reviewedAt));
    const dismissedCount = items.filter(item=>item.status==="rejected" && inWindow(item.reviewedAt)).length;
    const newest = (rows,key)=>rows.slice().sort((a,b)=>(Date.parse(b[key])||0)-(Date.parse(a[key])||0));
    return {startDay,newPending:newest(newPending,"createdAt"),otherPending:newest(otherPending,"createdAt"),
      approved:newest(approved,"reviewedAt"),dismissedCount};
  }

  // Explicit decision-document titles only; a report about liquidation
  // preferences or a deck describing voting rights is not itself a consent.
  // Shared by inbox/briefing and server routing. Labels are review cues, not
  // conclusions about legal obligations or issuer status.
  function bvDecisionDocumentTitle(value) {
    const title = String(value || "").slice(0,500).replace(/\.[a-z0-9]{1,10}$/i,"").replace(/[_–—-]+/g," ");
    return /\b(?:(?:shareholder|stockholder|member|board|partner) (?:written )?consent|written consent of (?:the )?(?:shareholders|stockholders|members|board|partners)|consent solicitation|consent to (?:liquidation|dissolution)|(?:notice of |plan of )(?:liquidation|dissolution)|(?:liquidation|dissolution) (?:notice|plan|vote|resolution)|chapter (?:7|11) (?:liquidation|bankruptcy|notice)|bankruptcy notice|proxy (?:ballot|voting|vote)|voting instructions|(?:shareholder|stockholder|member) (?:written )?resolution)\b/i.test(title);
  }

  function bvDecisionDocumentSource(source) {
    if (bvDecisionDocumentTitle(source?.subject)||bvDecisionDocumentTitle(source?.filename)) return true;
    return ["documents","attachments","pdfAttachments","unresolvedAttachments","skippedAttachments"].some(key=>
      Array.isArray(source?.[key]) && source[key].some(doc=>bvDecisionDocumentTitle(doc?.name || doc?.filename)));
  }

  // This is a source-metadata cue, never a confirmed offer, legal entity,
  // transaction, or permission to widen an existing sender scope.
  function bvOpportunityTitle(value) {
    return /\b(?:investment opportunit(?:y|ies)|co[ -]?investment opportunit(?:y|ies)|invitation to invest|new fund (?:launch|offering)|new investment offering|fundraising opportunity|investment solicitation)\b/i.test(String(value||"").slice(0,500).replace(/[_–—]+/g," "));
  }

  // Shared source-title cues: existing stored Inbox candidates never establish an
  // offer merely by title. This is a read-only review classification, not a
  // dismissal, alteration of saved proposals, or conclusion about attachments.
  const titleCue=/\b(?:investment opportunit(?:y|ies)|co[- ]?investment|invitation to invest|private placement|fund (?:launch|offering|raise)|fundrais(?:e|ing) opportunity|investment (?:deck|teaser|offering|solicitation)|investor (?:deck|teaser)|acquisition opportunity|deal opportunity|capital raise|seed round|series [a-e] round|bridge round|new fund|offering memorandum|pitch deck|seeking investors)\b/i;
  const researchTitle=/\b(?:family office insider|what should investors watch|market (?:outlook|commentary|insights|recap)|key themes|investment outlook|market perspectives|economic outlook)\b/i;
  const recruitmentTitle=/(?:\b(?:resume|résumé|curriculum vitae)\s*$|\b(?:candidate|attached|updated|my|his|her)\s+(?:resume|résumé)(?:\s|$)|\b(?:resume|résumé)\s+(?:for|of)\b|\b(?:job|employment|career)\s+(?:candidate|application|opportunity)\b)/i;
  const resumeVerb=/\b(?:will|to|may|can|shall|could|should|would|must|might)\s+resume\s*$/i;
  function bvInboxDiscoveryOfferingTitle(value) {return titleCue.test(String(value||""));}
  function bvInboxDiscoveryResearchTitle(value) {return researchTitle.test(String(value||""));}
  function bvInboxDiscoveryTitleCaution(value,sender) {
    const subject=String(value||"").replace(/[\x00-\x1f\x7f]+/g," ").replace(/\s+/g," ").trim().slice(0,500);
    if (/\b(?:BV Intelligence|chief of staff brief(?:ing)?|(?:morning|evening) executive brief(?:ing)?|morning action brief|evening tomorrow brief|investment intelligence brief|(?:daily|weekly) (?:investment |portfolio |intelligence )?(?:brief(?:ing)?|summary|digest)|automated report|delivery failure|undeliverable|out of office)\b/i.test(subject) ||
      /^(?:mailer-daemon|postmaster)@/i.test(String(sender||""))) return {kind:"briefing",reason:"Briefing, digest or mail-system title; review the original rather than treating it as an offering."};
    if(recruitmentTitle.test(subject)&&!resumeVerb.test(subject))
      return {kind:"recruitment",reason:"Recruitment or resume title; check original context, not a confirmed deal."};
    if(researchTitle.test(subject)&&!titleCue.test(subject))
      return {kind:"research",reason:"Market commentary or research title without an explicit offering title; verify whether the original includes a distinct offering."};
    return null;
  }
  function bvInboxDiscoveryProposalCaution(proposal) {
    return proposal?.status==="pending"&&proposal.proposalType==="new-deal"&&
      proposal.sourceType==="Inbox opportunity discovery"&&!bvDecisionDocumentSource(proposal)
      ?bvInboxDiscoveryTitleCaution(proposal.subject,proposal.sender):null;
  }

  // For pending opportunity reviews the form's default proposed entity is not
  // evidence of an owner. A confirmed choice or a linked investment can supply
  // context; all-sender discoveries require explicit confirmation regardless.
  function bvPendingOpportunityEntity(item) {
    const clean=value=>typeof value==="string"?value.replace(/\s+/g," ").trim().slice(0,160):"";
    if(item?.sourceType==="Inbox opportunity discovery"&&item.entityConfirmed!==true)return "Entity unconfirmed";
    return clean(item?.investment?.entity)||(item?.entityConfirmed===true?clean(item.proposedEntity):"")||"Entity unconfirmed";
  }

  // Pending intake is the discovery pipeline, NOT the saved investment
  // pipeline. Unknown scope is unavailable, not zero. Never count existing
  // updates, ambiguous matches, legal decisions or reviewed items as new leads.
  function buildBvPipelineReview(proposals, now = new Date()) {
    if (!Array.isArray(proposals)) return null;
    const recent = buildBvRecentProposalActivity(proposals,now);
    const recentIds = new Set((recent?.newPending||[]).map(item=>item.id));
    const pending = proposals.filter(item=>item?.id && item.status==="pending");
    const seen = new Set();
    const rows = [];
    const clean=(v,max=160)=>typeof v==="string"?v.replace(/\s+/g," ").trim().slice(0,max):"";
    for(const item of pending) {
      if(seen.has(item.id)) continue;
      seen.add(item.id);
      const name=clean(item.dealData?.companyName?.value || item.opportunityName || item.investment?.company);
      const decision=bvDecisionDocumentSource(item);
      if(!decision && item.proposalType!=="new-deal")continue;
      const claim=item.dealData?.companyName;
      const literal=value=>String(value||"").toLowerCase().replace(/[^a-z0-9]+/g," ").trim();
      const exactName=literal(claim?.value);
      const supportedName=exactName&&(claim?.evidenceStatus==="confirmed"||(claim?.evidenceStatus==="verified"&&(" "+literal(claim.sourceEvidence)+" ").includes(" "+exactName+" ")));
      const caution=bvInboxDiscoveryProposalCaution(item);
      const lane=decision?"decision-review":caution?"source-type-review":item.sourceType==="Inbox opportunity discovery"?"inbox-discovery":item.matchResult?.status==="no-match" && name && supportedName?"potential-opportunity":"identity-review";
      rows.push({id:item.id,lane,name:name||"Unidentified source",entity:bvPendingOpportunityEntity(item),
        date:reportCalendarDate(item.sourceDate),createdAt:clean(item.createdAt,80),recent:recentIds.has(item.id),...(caution?{caution:caution.reason}:{})});
    }
    rows.sort((a,b)=>(Date.parse(b.createdAt)||0)-(Date.parse(a.createdAt)||0)||a.name.localeCompare(b.name));
    const group=lane=>{const items=rows.filter(row=>row.lane===lane);return {count:items.length,newlyStaged:recent?items.filter(item=>item.recent).length:null,items:items.slice(0,8),omitted:Math.max(0,items.length-8)};};
    return {opportunities:group("potential-opportunity"),identityReview:group("identity-review"),decisionReview:group("decision-review"),inboxDiscovery:group("inbox-discovery"),sourceTypeReview:group("source-type-review")};
  }

  // Coverage is about recorded dated reports, not real-time mailbox coverage.
  // Only explicitly funded/active private positions in the two target entities.
  function buildBvPortfolioCoverage(records, now = new Date()) {
    const day = reportCalendarDate(now instanceof Date && Number.isFinite(now.getTime()) ? now.toISOString() : now);
    const entities = new Set(["Beaman Ventures","Lee Beaman"]);
    const types = new Set(["Private Investment","Private Stock","Fund"]);
    const statuses = new Set(["Approved","Funded","Active","Partially Realized"]);
    const grouped = new Map();
    for (const record of Array.isArray(records) ? records : []) {
      const latest = record?.latest;
      if (!latest || !entities.has(latest.entity) || !types.has(latest.assetType) ||
          !statuses.has(latest.status) || latest.isWatchlistOnly || !String(latest.company || "").trim()) continue;
      const company = String(latest.company).trim();
      const key = latest.entity + "|" + company.toLowerCase();
      const dates = (Array.isArray(record.reportUpdates) ? record.reportUpdates : [])
        .filter(report => report && (!report.entity || report.entity === latest.entity))
        .map(report => reportCalendarDate(report.date))
        .filter(date => day && date && date <= day).sort();
      const date = dates[dates.length - 1] || "";
      const existing = grouped.get(key);
      if (!existing || date > existing.date) grouped.set(key,{company,entity:latest.entity,date,status:latest.status});
    }
    const rows = [...grouped.values()].map(row => {
      const ageDays = row.date ? Math.round((Date.parse(day+"T00:00:00Z") - Date.parse(row.date+"T00:00:00Z"))/86400000) : null;
      return {...row,ageDays,coverage:ageDays === null ? "missing" : ageDays > 90 ? "older" : "recent"};
    }).sort((a,b) => (a.date || "").localeCompare(b.date || "") || a.company.localeCompare(b.company) || a.entity.localeCompare(b.entity));
    return {day,rows,recent:rows.filter(row=>row.coverage==="recent").length,older:rows.filter(row=>row.coverage==="older").length,missing:rows.filter(row=>row.coverage==="missing").length};
  }

  // Review hints for specifically identified legacy holdings. These do not
  // change asset type, ownership, reporting dates, or the saved denominator.
  // Do not recommend expanding automatic private-report senders for an
  // ambiguous security, physical asset or note until the owner confirms it.
  function bvReportingReviewLane(row) {
    const name=String(row?.company||"").toLowerCase().replace(/[^a-z0-9]/g,"");
    if (/^publicsquare(?:inc|llc)?$/.test(name))return "public-security-review";
    if (/^1500demon(?:breun|bruen)(?:parcel)?$/.test(name))return "parcel-statement-review";
    if (name==="gold")return "custody-statement-review";
    if (/^tynehouseproperties(?:llc)?$/.test(name)||name==="huseyinustunkaya")return "loan-statement-review";
    return "private-report-review";
  }

  // Partition the existing saved-record denominator, not the holdings.
  // Review lanes are conservative name cues, never asset classification or
  // an instruction to contact a sender. Every authorized row remains visible.
  function buildBvReportingReviewQueue(coverage) {
    if (!Array.isArray(coverage?.rows)) return null;
    const labels = [
      ["private-report-review","Private company or fund report review"],
      ["public-security-review","Public security and custodian review"],
      ["loan-statement-review","Loan and note statement review"],
      ["parcel-statement-review","Parcel statement review"],
      ["custody-statement-review","Custody and asset classification review"]
    ];
    const lanes=labels.map(([id,label])=>{
      const rows=coverage.rows.filter(row=>bvReportingReviewLane(row)===id);
      return {id,label,count:rows.length,rows,
        recent:rows.filter(row=>row.coverage==="recent").length,
        older:rows.filter(row=>row.coverage==="older").length,
        missing:rows.filter(row=>row.coverage==="missing").length};
    });
    return {count:coverage.rows.length,privateCount:lanes[0].count,
      privateGaps:lanes[0].older+lanes[0].missing,
      classificationCount:coverage.rows.length-lanes[0].count,lanes};
  }

  // A pending item is only a review lead, not a dated report or coverage.
  // Match the current exact saved holding ID AND company/entity; do not
  // associate a similarly named holding, former record, or new opportunity.
  // Keep all record and source identifiers out of the returned view model.
  function buildBvPendingEvidenceReview(coverage,records,proposals) {
    if (!Array.isArray(coverage?.rows)||!Array.isArray(records)||!Array.isArray(proposals)||!reportCalendarDate(coverage.day)) return null;
    const owners=new Set(["Beaman Ventures","Lee Beaman"]);
    const statuses=new Set(["Approved","Funded","Active","Partially Realized"]);
    const privateTypes=new Set(["Private Investment","Private Stock","Fund"]);
    const norm=value=>typeof value==="string"?value.trim().toLowerCase():"";
    const same=(a,b)=>Boolean(norm(a?.company))&&norm(a.company)===norm(b?.company)&&a.entity===b.entity;
    const identities=new Map(),idCounts=new Map();
    for(const record of records) {
      const latest=record?.latest;
      if(typeof latest?.id==="string"&&latest.id)idCounts.set(latest.id,(idCounts.get(latest.id)||0)+1);
      if(!latest||typeof latest.id!=="string"||!latest.id||!owners.has(latest.entity)||!norm(latest.company)||latest.isWatchlistOnly||
         !statuses.has(latest.status)||!privateTypes.has(latest.assetType))continue;
      const holdingKey=JSON.stringify([latest.entity,norm(latest.company)]);
      if(!identities.has(holdingKey))identities.set(holdingKey,[]);
      identities.get(holdingKey).push(latest);
    }
    const pendingById=new Map(),proposalIdCounts=new Map();
    for(const p of proposals)if(typeof p?.id==="string"&&p.id)proposalIdCounts.set(p.id,(proposalIdCounts.get(p.id)||0)+1);
    for(const p of proposals) {
      const date=reportCalendarDate(p?.sourceDate);
      if(!p||p.status!=="pending"||p.proposalType!=="investment-update"||bvDecisionDocumentSource(p)||!p.id||proposalIdCounts.get(p.id)!==1||
         typeof p.investmentId!=="string"||!p.investmentId||p.investment?.id!==p.investmentId||!date||date>coverage.day||
         p.supersededAt||p.supersededByProposalIds?.length||p.matchResult?.status==="ambiguous")continue;
      if(!pendingById.has(p.investmentId))pendingById.set(p.investmentId,[]);
      pendingById.get(p.investmentId).push({p,date});
    }
    const gaps=coverage.rows.filter(row=>bvReportingReviewLane(row)==="private-report-review"&&["missing","older"].includes(row.coverage));
    const review=[];
    for(const gap of gaps) {
      const matches=identities.get(JSON.stringify([gap.entity,norm(gap.company)]))||[];
      if(matches.length!==1||idCounts.get(matches[0].id)!==1)continue;
      const current=matches[0],linked=(pendingById.get(current.id)||[]).filter(({p})=>p.entityId===current.entity&&same(p.investment,current));
      if(!linked.length)continue;
      const periods=new Set();
      for(const {p,date} of linked) {
        const h=p.extractedData?.historicalReport;
        const quarter=/^Q([1-4]) (20\d{2})$/.exec(h?.period||"");
        const periodEnd=quarter?new Date(Date.UTC(Number(quarter[2]),Number(quarter[1])*3,0)).toISOString().slice(0,10):"";
        // Only the dedicated controlled historical format supplies a period.
        // General proposal subject, dates and model guesses are not periods.
        if(/^historical-report-[a-f0-9]{24}$/.test(p.opportunityId||"")&&
           ["Historical quarterly PDF","Historical quarterly email"].includes(p.sourceType)&&same(h,current)&&
           periodEnd&&periodEnd<=date&&
           /^[a-f0-9]{64}$/.test(h?.previewFingerprint||"")&&
           Array.isArray(h.passages)&&h.passages.length&&Array.isArray(p.proposedChanges)&&p.proposedChanges.length===0)periods.add(h.period);
      }
      review.push({company:gap.company,entity:gap.entity,coverage:gap.coverage,
        pendingCount:linked.length,latestSourceDate:linked.map(r=>r.date).sort().at(-1),controlledPeriods:[...periods].sort()});
    }
    return {ordinaryGapCount:gaps.length,linkedGapCount:review.length,
      withoutLinkedCount:gaps.length-review.length,pendingCount:review.reduce((sum,row)=>sum+row.pendingCount,0),rows:review};
  }

  // A read-only recovery worklist joins independently scoped snapshots. Any
  // mismatch is unavailable, not a zero-count claim or inferred route.
  // Do not let a task or configured sender imply that a report was received.
  function buildBvRecoveryWorklist(coverage,evidence,followUp,audit) {
    if (!reportCalendarDate(coverage?.day)||!Array.isArray(coverage?.rows)||
        !Array.isArray(evidence?.rows)||!Array.isArray(followUp?.gaps)||
        !Array.isArray(audit?.rows)||followUp.day!==coverage.day||audit.day!==coverage.day||
        audit.source!=="latest-saved-contact"||audit.total!==coverage.rows.length) return null;
    const owners=new Set(["Beaman Ventures","Lee Beaman"]);
    const key=row=>typeof row?.company==="string"&&row.company.trim()&&owners.has(row.entity)
      ? JSON.stringify([row.entity,row.company]) : "";
    function index(rows) {
      const map=new Map();
      for(const row of rows){
        const k=key(row);
        if(!k||map.has(k))return null;
        map.set(k,row);
      }
      return map;
    }
    const positions=index(coverage.rows),routes=index(audit.rows),pending=index(evidence.rows),tasks=index(followUp.gaps);
    if(!positions||!routes||!pending||!tasks||routes.size!==positions.size)return null;
    const allGaps=coverage.rows.filter(r=>["missing","older"].includes(r.coverage));
    if(tasks.size!==allGaps.length)return null;
    const gaps=allGaps.filter(r=>bvReportingReviewLane(r)==="private-report-review");
    if(evidence.ordinaryGapCount!==gaps.length||evidence.linkedGapCount!==pending.size||
       evidence.withoutLinkedCount!==gaps.length-pending.size||evidence.pendingCount!==evidence.rows.reduce((sum,r)=>sum+r.pendingCount,0))return null;
    const allowedRoutes=new Set(["configured-route","report-review-only","shared-advisor-only","no-known-route"]);
    for(const row of coverage.rows){
      const route=routes.get(key(row));
      if(!route||route.reportCoverage!==row.coverage||route.lastReportDate!==row.date||
         route.positionStatus!==row.status||route.reportingReviewLane!==bvReportingReviewLane(row)||
         !allowedRoutes.has(route.routingStatus))return null;
      if(route.routingStatus==="report-review-only" &&
         (!Number.isSafeInteger(route.reviewOnlySenderCount)||route.reviewOnlySenderCount<1||route.scopedSenderCount!==0))return null;
    }
    for(const row of allGaps){
      const task=tasks.get(key(row));
      if(!task||task.coverage!==row.coverage||task.date!==row.date||task.status!==row.status||
         typeof task.hasReportTask!=="boolean")return null;
    }
    const ordinary=index(gaps);
    for(const row of evidence.rows){
      const gap=ordinary.get(key(row));
      if(!gap||gap.coverage!==row.coverage||!Number.isSafeInteger(row.pendingCount)||row.pendingCount<1)return null;
    }
    const definitions=[
      ["pending","Review existing pending evidence"],
      ["configured","Inspect prior correspondence on configured automatic routes"],
      ...(gaps.some(r=>routes.get(key(r))?.routingStatus==="report-review-only")?[["review-only","Inspect original report-only sources manually"]]:[]),
      ["shared","Verify holding identity in shared-advisor correspondence"],
      ["contact","Find or verify a direct reporting contact"]
    ];
    const groups=definitions.map(([id,label])=>({id,label,rows:[]}));
    for(const row of gaps){
      const k=key(row),route=routes.get(k),p=pending.get(k),task=tasks.get(k);
      const id=p?"pending":route.routingStatus==="configured-route"?"configured":route.routingStatus==="report-review-only"?"review-only":route.routingStatus==="shared-advisor-only"?"shared":"contact";
      groups.find(g=>g.id===id).rows.push({company:row.company,entity:row.entity,
        coverage:row.coverage,lastReportDate:row.date,route:route.routingStatus,
        pendingCount:p?.pendingCount||0,hasReportTask:task.hasReportTask});
    }
    return {day:coverage.day,ordinaryGapCount:gaps.length,separateReviewCount:coverage.rows.length-
      coverage.rows.filter(r=>bvReportingReviewLane(r)==="private-report-review").length,
      groups:groups.map(g=>({...g,count:g.rows.length}))};
  }

  // A saved asset type, not a ticker or name match, determines public routing.
  // Records of both types are only flagged; a private instrument can coexist
  // with public shares in the same issuer and must not be migrated implicitly.
  function buildBvPublicStockReporting(investments) {
    const entities = new Set(["Beaman Ventures", "Lee Beaman"]);
    const activeStatus = new Set(["Approved", "Funded", "Active", "Partially Realized"]);
    const privateTypes = new Set(["Private Investment", "Private Stock", "Fund"]);
    const visible = (Array.isArray(investments) ? investments : []).filter(row =>
      row && entities.has(row.entity) && activeStatus.has(row.status) && !row.isWatchlistOnly &&
      typeof row.company === "string" && row.company.trim());
    const issuerKey = row => row.entity + "|" + row.company.toLowerCase().replace(/[^a-z0-9]/g, "");
    const privateIssuers = new Set(visible.filter(row => privateTypes.has(row.assetType)).map(issuerKey));
    const rows = visible.filter(row => row.assetType === "Public Stock").map(row => {
      const rawTicker = String(row.ticker || "").trim().toUpperCase();
      const ticker = /^[A-Z0-9][A-Z0-9.-]{0,15}$/.test(rawTicker) ? rawTicker : "";
      return {
        company: row.company.trim(), entity: row.entity, status: row.status, ticker,
        exchange: ticker ? String(row.exchange || "").trim().slice(0, 40) : "",
        similarPrivateRecord: issuerKey(row).split("|")[1] !== "" && privateIssuers.has(issuerKey(row))
      };
    });
    return rows.sort((a,b) => a.company.localeCompare(b.company) || a.entity.localeCompare(b.entity) || a.ticker.localeCompare(b.ticker));
  }

  function buildBvFollowUpQueue(coverage, tasks, now = new Date()) {
    const day = reportCalendarDate(now instanceof Date && Number.isFinite(now.getTime()) ? now.toISOString() : now);
    const key = (company, entity) => String(entity || "").trim().toLowerCase() + "|" +
      String(company || "").trim().toLowerCase().replace(/\s+/g, " ");
    const positions = new Map((Array.isArray(coverage?.rows) ? coverage.rows : []).map(row => [key(row.company,row.entity),row]));
    const openStatuses = new Set(["Open","In progress","Blocked"]);
    const seen = new Set();
    const tracked = new Set();
    const actions = [];
    for (const task of Array.isArray(tasks) ? tasks : []) {
      if (!task || !task.id || seen.has(task.id) || !openStatuses.has(task.status)) continue;
      const positionKey = key(task.company,task.entity);
      const position = positions.get(positionKey);
      if (!position) continue;
      seen.add(task.id);
      const dueDate = reportCalendarDate(task.dueDate);
      const timing = !day || !dueDate ? "undated" : dueDate < day ? "overdue" : dueDate === day ? "today" : "upcoming";
      const title = String(task.title || "").trim();
      if (/\b(?:report(?:s|ing)?|investor update|quarterly update|financial statements)\b/i.test(title)) tracked.add(positionKey);
      actions.push({id:String(task.id),company:position.company,entity:position.entity,title:title || "(Untitled task)",
        status:task.status,priority:String(task.priority || ""),assignee:String(task.assignee || ""),dueDate,timing});
    }
    const rank = {overdue:0,today:1,upcoming:2,undated:3};
    const priorityRank = {High:0,Medium:1,Low:2};
    actions.sort((a,b)=>rank[a.timing]-rank[b.timing] || (a.dueDate || "").localeCompare(b.dueDate || "") ||
      (priorityRank[a.priority] ?? 3)-(priorityRank[b.priority] ?? 3) || a.title.localeCompare(b.title) || a.id.localeCompare(b.id));
    const gaps = [...positions.values()].filter(row=>["missing","older"].includes(row.coverage)).map(row=>({
      company:row.company,entity:row.entity,status:row.status,date:row.date,coverage:row.coverage,
      hasReportTask:tracked.has(key(row.company,row.entity))
    }));
    return {day,actions,gaps,overdue:actions.filter(row=>row.timing==="overdue").length,
      today:actions.filter(row=>row.timing==="today").length,
      blocked:actions.filter(row=>row.status==="Blocked").length,
      untrackedGaps:gaps.filter(row=>!row.hasReportTask).length};
  }

  // One deterministic, bounded internal briefing model. Input arrays must
  // already be scoped to the current authorized account. Null means unavailable,
  // not zero; no mailbox read, model call, external delivery, or state mutation.
  function buildBvConsolidatedBrief({proposals=null,coverage=null,records=null,followUp=null,intakeConfig={},intakeRun=undefined} = {}, now = new Date()) {
    const day = reportCalendarDate(now instanceof Date && Number.isFinite(now.getTime()) ? now.toISOString() : now);
    const clean = (value, max=220) => typeof value === "string" ? value.replace(/\s+/g," ").trim().slice(0,max) : "";
    const brief = Array.isArray(proposals) ? buildBvDailyBrief(proposals,now) : null;
    const proposalRow = item => {
      const pendingOpportunity=item.status==="pending"&&item.proposalType==="new-deal";
      const caution=bvInboxDiscoveryProposalCaution(item);
      const inboxDiscovery=pendingOpportunity&&item.sourceType==="Inbox opportunity discovery";
      return {
        company:clean(item.investment?.company || item.dealData?.companyName?.value || item.opportunityName) || "Unmatched investment",
        entity:pendingOpportunity?bvPendingOpportunityEntity(item):clean(item.investment?.entity || item.proposedEntity || item.entityId) || "Entity not identified",
        type:bvDecisionDocumentSource(item)?"Decision-document review":caution?"Source-type caution — verify original":inboxDiscovery?"Business Inbox discovery — verify source":item.proposalType === "new-deal" ? (item.matchResult?.status === "ambiguous" ? "Ambiguous review" : "Potential new deal") : "Existing investment update",
        subject:clean(item.subject) || "No subject",
        sourceDate:reportCalendarDate(item.sourceDate),
        summary:clean((caution?caution.reason+" ":"")+formatAiUpdateProposalSummary(item),360) || "No summary recorded"
      };
    };
    const group = (items,limit) => ({count:items.length,items:items.slice(0,limit).map(proposalRow),omitted:Math.max(0,items.length-limit)});
    const activity = brief ? buildBvRecentProposalActivity(proposals,now) : null;
    const proposalSummary = brief ? {
      newPending:group(brief.newPending,6),backlog:group(brief.backlog,4),
      approved:group(brief.approved,6),dismissed:brief.dismissedCount,
      reportingWindow:activity ? {startDay:activity.startDay,newPending:group(activity.newPending,6),
        otherPending:group(activity.otherPending,4),approved:group(activity.approved,6),dismissed:activity.dismissedCount} : null
    } : null;
    const reportingQueue=coverage?.day===day ? buildBvReportingReviewQueue(coverage) : null;
    const coverageSummary = coverage?.day === day && Array.isArray(coverage.rows) ? {
      count:coverage.rows.length,recent:coverage.recent,older:coverage.older,missing:coverage.missing,
      reportingReview:reportingQueue?{privateCount:reportingQueue.privateCount,privateGaps:reportingQueue.privateGaps,classificationCount:reportingQueue.classificationCount,lanes:reportingQueue.lanes.map(({id,label,count,recent,older,missing})=>({id,label,count,recent,older,missing}))}:null,
      byEntity:["Beaman Ventures","Lee Beaman"].map(entity=>{
        const rows=coverage.rows.filter(row=>row.entity===entity);
        return {entity,count:rows.length,recent:rows.filter(row=>row.coverage==="recent").length,
          older:rows.filter(row=>row.coverage==="older").length,missing:rows.filter(row=>row.coverage==="missing").length};
      })
    } : null;
    let taskSummary=null;
    if (coverageSummary && followUp?.day===day && Array.isArray(followUp.actions) && Array.isArray(followUp.gaps)) {
      const attention=followUp.actions.filter(task=>["overdue","today"].includes(task.timing)||task.status==="Blocked");
      const privateGaps=followUp.gaps.filter(row=>bvReportingReviewLane(row)==="private-report-review");
      const classificationGaps=followUp.gaps.length-privateGaps.length;
      const gaps=followUp.gaps.filter(row=>!row.hasReportTask);
      const ordinaryUntracked=privateGaps.filter(row=>!row.hasReportTask);
      const summarizeGap=row=>({company:clean(row.company),entity:clean(row.entity),date:row.date,coverage:row.coverage,status:row.status});
      taskSummary={open:followUp.actions.length,overdue:followUp.overdue,today:followUp.today,blocked:followUp.blocked,
        attentionCount:attention.length,attention:attention.slice(0,10).map(task=>({
          company:clean(task.company),entity:clean(task.entity),title:clean(task.title),status:clean(task.status),
          timing:task.timing,dueDate:task.dueDate,assignee:clean(task.assignee)||"Unassigned",priority:clean(task.priority)
        })),attentionOmitted:Math.max(0,attention.length-10),gapCount:followUp.gaps.length,
        privateGapCount:privateGaps.length,classificationGapCount:classificationGaps,
        untrackedGaps:gaps.length,gapExamples:gaps.slice(0,5).map(summarizeGap),
        privateUntrackedGaps:ordinaryUntracked.length,privateGapExamples:ordinaryUntracked.slice(0,5).map(summarizeGap)};
    }
    const intake=buildBvIntelligenceStatus(intakeConfig,intakeRun);
    const pendingEvidence=coverage?.day===day?buildBvPendingEvidenceReview(coverage,records,proposals):null;
    return {day,proposalSummary,coverageSummary,taskSummary,pendingEvidence,intake,pipelineReview:buildBvPipelineReview(proposals,now),
      ready:Boolean(day&&proposalSummary&&coverageSummary&&taskSummary)};
  }

  function formatBvConsolidatedBriefText(brief, {automaticMonitorText=""} = {}) {
    const lines=["BV INTELLIGENCE — INTERNAL DAILY BRIEF", (brief.day || "Date unavailable") + " (Central time)",
      "Internal review only. Pending claims are unapproved; approval is a recorded decision, not independent verification.",
      "No email has been sent. Portfolio and mailbox coverage are limited to recorded sources and authorized views."];
    const intake=brief.intake||{};
    // The automatic poller and manual/recovery runs have separate checkpoints.
    // Only the authorized server snapshot supplies automatic health; never infer
    // it from the manual run or disclose it in an ordinary editor preview.
    if (automaticMonitorText) lines.push("", automaticMonitorText.trim());
    lines.push("", "MANUAL INTAKE STATUS (LAST RECORDED RUN)", [intake.mode,intake.scope,intake.kind,intake.status,intake.timestamp].filter(Boolean).join(" • "));
    if (!automaticMonitorText) lines.push("Current automatic poll health is not included in this view.");
    if(intake.recorded) lines.push("Checked "+(intake.counts.checked??"unknown")+"; processed "+(intake.counts.processed??"unknown")+"; skipped "+(intake.counts.skipped??"unknown")+"; failed "+(intake.counts.failed??"unknown")+"; proposals staged "+(intake.counts.proposalsCreated??"unknown")+".");
    if(intake.scanLimitReached) lines.push("Scan limit reached; older messages may remain.");
    if(intake.kind==="Single-source recovery") lines.push("Only one selected source was recovered, not the full inbox.");
    const tasks=brief.taskSummary;
    lines.push("", "TASKS REQUIRING ATTENTION");
    if(!tasks) lines.push("Unavailable until current portfolio and task records load.");
    else {
      lines.push(tasks.open+" open linked tasks; "+tasks.overdue+" overdue; "+tasks.today+" due today; "+tasks.blocked+" blocked.");
      for(const item of tasks.attention) lines.push("- "+item.title+" — "+item.company+" / "+item.entity+" | "+item.status+" | "+(item.dueDate||"No valid due date")+" | "+item.assignee);
      if(tasks.attentionOmitted) lines.push("+"+tasks.attentionOmitted+" more attention tasks in the follow-up panel.");
    }
    lines.push("", "NEW INVESTMENT OPPORTUNITIES — PENDING PIPELINE REVIEW");
    const pipeline=brief.pipelineReview;
    if(!pipeline)lines.push("Opportunity review unavailable until authorized proposals load.");
    else {
      for(const [label,group] of [["Potential new opportunities",pipeline.opportunities],["Business Inbox discoveries — verify source",pipeline.inboxDiscovery],["Source-type caution — verify original (not dismissed)",pipeline.sourceTypeReview],["Identity or existing-match review",pipeline.identityReview],["Separate decision-document review",pipeline.decisionReview]].filter(([,group])=>group)) {
        lines.push(label+": "+group.count+(group.newlyStaged===null?"":" ("+group.newlyStaged+" newly staged in the reporting window)"));
        for(const item of group.items)lines.push("- "+item.name+" | "+(item.date||"Source date unknown")+" | "+item.entity+(item.caution?" | "+item.caution:""));
        if(group.omitted)lines.push("+"+group.omitted+" more in the full inbox.");
      }
      lines.push("Pending detections are not saved pipeline records, commitments or funded investments. Verify source, legal vehicle, owner and duplicate checks before approving a new lead.");
    }
    lines.push("", "INVESTMENT REVIEW");
    const p=brief.proposalSummary;
    if(!p) lines.push("Proposal queue unavailable.");
    else {
      const window=p.reportingWindow;
      if(window) lines.push("Reporting window: since "+window.startDay+" at 7 AM Central through this snapshot. Recent activity can overlap when a briefing is generated after 7 AM.");
      const groups=window ? [["Newly staged in the reporting window (pending)",window.newPending],["Other pending proposals (older or unconfirmed date)",window.otherPending],["Approved in the reporting window (recorded decisions)",window.approved]] :
        [["Newly staged today (pending)",p.newPending],["Earlier pending proposals",p.backlog],["Approved today (recorded decisions)",p.approved]];
      for(const [title,group] of groups) {
        lines.push(title+" ("+group.count+")");
        for(const item of group.items) lines.push("- "+item.company+" / "+item.entity+" | "+item.type+" | Source "+(item.sourceDate||"date unknown")+" | "+item.subject+" — "+item.summary);
        if(group.omitted) lines.push("+"+group.omitted+" more in the full inbox/history.");
      }
      lines.push(window ? window.dismissed+" dismissed in the reporting window." : p.dismissed+" dismissed today.");
    }
    lines.push("", "RECORDED PRIVATE PORTFOLIO COVERAGE");
    const c=brief.coverageSummary;
    if(!c) lines.push("Portfolio coverage unavailable.");
    else {
      lines.push(c.count+" positions: "+c.recent+" within 90 days, "+c.older+" older, "+c.missing+" missing dated reports.");
      for(const row of c.byEntity) lines.push("- "+row.entity+": "+row.count+" positions; "+row.recent+" recent; "+row.older+" older; "+row.missing+" missing.");
      if(c.reportingReview) {
        const r=c.reportingReview;
        lines.push("Review routing (saved classifications unchanged): "+r.privateCount+" private-report review; "+r.classificationCount+" separate classification or statement review.");
        for(const lane of r.lanes.filter(l=>l.count)) lines.push("- "+lane.label+": "+lane.count+" positions"+(lane.id==="private-report-review"?"; "+(lane.older+lane.missing)+" recorded report gaps":"; verify the appropriate statement or security, regardless of report age")+".");
      }
      lines.push("Approved status does not confirm funding. Missing dates are not evidence of no activity; 90 days is a review aid.");
    }
    if(brief.pendingEvidence) {
      const evidence=brief.pendingEvidence;
      lines.push("", "PENDING EVIDENCE FOR ORDINARY REPORT GAPS");
      lines.push(evidence.linkedGapCount+" of "+evidence.ordinaryGapCount+" ordinary report-gap positions have "+evidence.pendingCount+" exact-linked pending updates; "+evidence.withoutLinkedCount+" have no qualifying linked pending update in this view.");
      for(const row of evidence.rows.slice(0,8)) lines.push("- "+row.company+" / "+row.entity+": "+row.pendingCount+" pending update(s); latest source correspondence "+row.latestSourceDate+(row.controlledPeriods.length?"; controlled historical review period(s): "+row.controlledPeriods.join(", "):"; period not established by this review")+".");
      if(evidence.rows.length>8)lines.push("+"+(evidence.rows.length-8)+" more in the portfolio review panel.");
      lines.push("Review existing pending evidence before pursuing another report. Pending updates are not approved reporting, and an unlinked gap is not proof that no report exists.");
    }
    if(tasks) {
      lines.push("", "REPORTING GAP REVIEW");
      if(Number.isInteger(tasks.privateGapCount)) {
        lines.push(tasks.gapCount+" recorded gaps in the saved private-position scope; "+tasks.privateGapCount+" ordinary private-report gaps, "+tasks.classificationGapCount+" separate statement or classification gaps.");
        lines.push(tasks.privateUntrackedGaps+" ordinary private-report gaps without an open linked task with an explicitly report-related title.");
      } else lines.push(tasks.gapCount+" recorded gaps; "+tasks.untrackedGaps+" without an open linked task with an explicitly report-related title.");
      const examples=tasks.privateGapExamples??tasks.gapExamples;
      for(const row of examples) lines.push("- "+row.company+" / "+row.entity+": "+(row.date?"Last recorded "+row.date:"No dated report recorded")+(row.status==="Approved"?" (funding not inferred)":""));
      if((tasks.privateUntrackedGaps??tasks.untrackedGaps)>examples.length) lines.push("See all gaps in the portfolio follow-up panel.");
      lines.push("Examples are sorted by recorded report age, not investment urgency; verify before outreach.");
    }
    return lines.join("\n");
  }

  function selectAiUpdateInboxProposals(proposals, showHistory = false) {
    const reviewed = new Set(["approved", "rejected", "superseded"]);
    return (Array.isArray(proposals) ? proposals : []).filter(proposal =>
      proposal && (showHistory ? reviewed.has(proposal.status) : proposal.status === "pending")
    );
  }

  function normalizeAiUpdateProposalCounts(data) {
    const statuses = ["pending", "approved", "rejected", "superseded"];
    const proposals = data && Array.isArray(data.proposals) ? data.proposals : null;
    return statuses.reduce((counts, status) => {
      counts[status] = proposals
        ? proposals.filter((proposal) => proposal && proposal.status === status).length
        : Number((data && data.counts && data.counts[status]) || 0);
      return counts;
    }, {});
  }

  function isVerified(item) {
    return String((item && item.evidenceStatus) || "").trim().toLowerCase() === "verified";
  }

  function isHighRiskNumeric(item) {
    const field = compactText(getItemField(item));
    return (
      parseAiNumericValue(getItemValue(item)) !== null &&
      /revenue|ebitda|cash|runway|valuation|ownership|capitalcall|distribution|commitment|debt|lineofcredit|loc|costbasis|nav|irr|moic|cashflow|recurringrevenue|mrr|arr|unit|units|kpi|pipeline/.test(field)
    );
  }

  function warningMessage(value) {
    if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
      return String(value).trim();
    }
    if (!value || typeof value !== "object" || Array.isArray(value)) {
      return "";
    }
    return String(
      value.message || value.reason || value.warning || value.detail || value.description || value.text || ""
    ).trim();
  }

  function getClaimNumericText(item) {
    const text = String(getItemValue(item) || "");
    const match = text.match(/\$?\s*[0-9]+(?:,[0-9]{3})*(?:\.[0-9]+)?\s*(?:m|mm|b|bn|k|thousand|million|billion)?/i);
    return match ? match[0].replace(/\s+/g, " ").trim() : "";
  }

  function getUserFacingFieldLabel(item) {
    const fieldText = `${getItemField(item)} ${(item && item.category) || ""} ${(item && item.summary) || ""}`;
    const normalized = compactText(fieldText);
    if (/mrr|monthlyrecurringrevenue|recurringrevenue/.test(normalized)) return "Monthly Recurring Revenue";
    if (/revenue/.test(normalized)) return "Revenue";
    if (/lineofcredit|loc|facility/.test(normalized)) return "Line of Credit";
    if (/unitssold|unitsold/.test(normalized)) return "Units Sold";
    if (/unitsinstalled|installed/.test(normalized)) return "Units Installed";
    if (/training|trainings/.test(normalized)) return "Trainings";
    return getItemField(item) || String((item && item.category) || "Claim").trim();
  }

  function claimIdentity(item) {
    const label = compactText(getUserFacingFieldLabel(item));
    const numeric = parseAiNumericValue(getClaimNumericText(item));
    const value = numeric !== null ? String(numeric) : compactText(getItemValue(item));
    return `${label}:${value}`;
  }

  function userFacingWarningForClaim(item) {
    const label = getUserFacingFieldLabel(item);
    const value = getClaimNumericText(item) || String(getItemValue(item) || "").trim();
    return `${label}${value ? `: ${value}` : ""} — Could not verify against source document.`;
  }

  function buildUserFacingWarnings(analysis) {
    const input = analysis && typeof analysis === "object" ? analysis : {};
    const claims = Array.isArray(input.unverifiedClaims) ? input.unverifiedClaims : [];
    const seen = new Set();
    const lines = [];
    claims.forEach((claim) => {
      const key = claimIdentity(claim);
      if (!key || seen.has(key)) {
        return;
      }
      seen.add(key);
      lines.push(userFacingWarningForClaim(claim));
    });
    return lines;
  }

  function isActionable(item) {
    return !(isHighRiskNumeric(item) && !isVerified(item));
  }

  function rejectedClaimFrom(item, source) {
    return {
      category: String((item && item.category) || "").trim(),
      field: getItemField(item),
      value: String(getItemValue(item) || "").trim(),
      currentValue: String((item && (item.currentValue || item.current_value || item.current)) || "").trim(),
      evidenceStatus: String((item && item.evidenceStatus) || "unresolved").trim() || "unresolved",
      sourceEvidence: String((item && item.sourceEvidence) || "").trim(),
      source
    };
  }

  function sanitizeForActionableView(analysis) {
    const input = analysis && typeof analysis === "object" ? analysis : {};
    const extractedFacts = Array.isArray(input.extractedFacts) ? input.extractedFacts : [];
    const proposedChanges = Array.isArray(input.proposedChanges) ? input.proposedChanges : [];
    const materialDevelopments = Array.isArray(input.materialDevelopments) ? input.materialDevelopments : [];
    const unverifiedClaims = Array.isArray(input.unverifiedClaims) ? input.unverifiedClaims.slice() : [];

    const safeFacts = extractedFacts.filter((fact) => {
      const safe = isActionable(fact);
      if (!safe) {
        unverifiedClaims.push(rejectedClaimFrom(fact, "extractedFacts"));
      }
      return safe;
    });
    const safeProposedChanges = proposedChanges.filter((change) => {
      const safe = isActionable(change);
      if (!safe) {
        unverifiedClaims.push(rejectedClaimFrom(change, "proposedChanges"));
      }
      return safe;
    });
    const safeDevelopments = materialDevelopments.filter((development) => {
      const safe = isVerified(development);
      if (!safe) {
        unverifiedClaims.push(rejectedClaimFrom(development, "materialDevelopments"));
      }
      return safe;
    });
    const rejectedCount =
      extractedFacts.length - safeFacts.length +
      proposedChanges.length - safeProposedChanges.length +
      materialDevelopments.length - safeDevelopments.length;

    return {
      ...input,
      extractedFacts: safeFacts,
      materialDevelopments: safeDevelopments,
      proposedChanges: safeProposedChanges,
      unverifiedClaims,
      userFacingWarnings: Array.isArray(input.userFacingWarnings) && input.userFacingWarnings.length
        ? input.userFacingWarnings
        : buildUserFacingWarnings({ ...input, unverifiedClaims }),
      whatChanged: rejectedCount
        ? ["No verified portfolio changes identified from this document."]
        : Array.isArray(input.whatChanged)
          ? input.whatChanged
          : []
    };
  }

  const reportDateFormatter = new Intl.DateTimeFormat("en-CA", {
    timeZone: "America/Chicago", year: "numeric", month: "2-digit", day: "2-digit"
  });

  function reportCalendarDate(value) {
    const raw = String(value || "").trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) {
      const date = new Date(raw + "T00:00:00Z");
      return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === raw ? raw : "";
    }
    if (!/^\d{4}-\d{2}-\d{2}T.+(?:Z|[+-]\d{2}:?\d{2})$/i.test(raw) ||
        !reportCalendarDate(raw.slice(0, 10))) return "";
    const date = new Date(raw);
    if (!Number.isFinite(date.getTime())) return "";
    const parts = Object.fromEntries(reportDateFormatter.formatToParts(date).map(({ type, value }) => [type, value]));
    return `${parts.year}-${parts.month}-${parts.day}`;
  }

  const reportTimeFormatter = new Intl.DateTimeFormat("en-US", {
    timeZone: "America/Chicago", month: "short", day: "numeric", year: "numeric",
    hour: "numeric", minute: "2-digit", timeZoneName: "short"
  });
  const reportDayFormatter = new Intl.DateTimeFormat("en-US", {
    timeZone: "UTC", month: "short", day: "numeric", year: "numeric"
  });

  function formatReportDateTime(value) {
    const raw = String(value || "").trim();
    const calendarDate = reportCalendarDate(raw);
    if (!calendarDate) return "";
    return raw === calendarDate
      ? reportDayFormatter.format(new Date(calendarDate + "T00:00:00Z"))
      : reportTimeFormatter.format(new Date(raw));
  }

  function formatReportMetadata(value) {
    return String(value || "").replace(/\b\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})\b/gi,
      (timestamp) => formatReportDateTime(timestamp) || timestamp);
  }

  function formatReportedMetricValue(value, unit) {
    const display = String(value ?? "");
    if (!display) return "—";
    const suffix = String(unit || "");
    if (/^[A-Z]{3}$/.test(suffix) && /^-?\d+(?:\.\d+)?$/.test(display)) {
      return new Intl.NumberFormat("en-US", {
        style: "currency", currency: suffix, currencyDisplay: suffix === "USD" ? "symbol" : "code",
        minimumFractionDigits: 0, maximumFractionDigits: 2
      }).format(Number(display));
    }
    if (!suffix || /^(count|customers?)$/i.test(suffix) || /[%x×]$/i.test(display) ||
        (/[$€£]/.test(display) && /^[A-Z]{3}$/.test(suffix)) || display.includes(suffix)) return display;
    return display + (/^[x%]$/i.test(suffix) ? "" : " ") + suffix;
  }

  // Report freshness is based on the date of the actual source, not its approval.
  function latestInvestorReport(rows) {
    return (Array.isArray(rows) ? rows : [])
      .map((row) => ({ row, day: reportCalendarDate(row?.aiSourceDate || row?.date) }))
      .filter(({ row, day }) => day && (row.title || row.summary || row.aiSummary || row.aiMetrics?.length))
      .sort((left, right) => right.day.localeCompare(left.day))[0]?.row || null;
  }

  function savedInvestorReportHighlights(row) {
    if (!row) return "";
    const metrics = (Array.isArray(row.aiMetrics) ? row.aiMetrics : [])
      .filter((metric) => metric && metric.role !== "prior" && metric.label && String(metric.value ?? "").trim());
    if (!row.aiProposalId || !metrics.length) return row.aiSummary || row.summary || row.keyMetrics || "";
    const lines = metrics.map((metric) => {
      const labels = [metric.label, metric.period, metric.role === "estimate" ? "forecast/estimate" : metric.role === "calculated" ? "calculated" : ""].filter(Boolean);
      const comparison = Number.isFinite(metric.changePercent) && metric.previousValue
        ? " (" + (metric.changePercent > 0 ? "+" : "") + metric.changePercent + "% from " + formatReportedMetricValue(metric.previousValue, metric.previousUnit) + ")" : "";
      return labels.join(" · ") + ": " + formatReportedMetricValue(metric.value, metric.unit) + comparison + ".";
    });
    for (const development of Array.isArray(row.aiMaterialDevelopments) ? row.aiMaterialDevelopments : []) {
      if (development?.evidenceStatus === "verified" && development.summary) lines.push(development.summary);
    }
    if (Number.isFinite(row.expectedMoic)) lines.push("Expected MOIC: " + row.expectedMoic.toFixed(2) + "×.");
    return [...new Set(lines)].map((line) => "• " + line).join("\n");
  }

  function reportSourceUrl(value) {
    const raw = String(value || "").trim();
    if (/^\/uploads\/[A-Za-z0-9._-]+$/.test(raw) && !/\/\.{1,2}$/.test(raw)) return raw;
    try {
      const url = new URL(raw);
      if (url.protocol === "https:" && !url.username && !url.password && !url.port &&
          ["outlook.office.com", "outlook.office365.com", "outlook.cloud.microsoft"].includes(url.hostname)) {
        return url.href;
      }
    } catch {
      return "";
    }
    return "";
  }

  function getReportUpdatesEmptyMessage(totalRows, visibleRows) {
    return Number(totalRows || 0) > 0 && Number(visibleRows || 0) === 0
      ? "No reports match the current filters."
      : "No saved updates or reports yet. Add your first monthly report, quarterly letter, capital call, or call note above.";
  }

  function shouldRefreshInvestmentsAfterAiProposalAction(action, result) {
    return action === "approve" && Boolean(result && result.proposal);
  }


  // Generate a read-only, exact-address pilot packet from the latest saved audit.
  // This is an estimate of contact matches; it is never an approval or a mailbox check.
  function buildBvSenderExpansionPacket(audit, selectedEmails) {
    const fail = reason => ({ready:false,reason});
    if (!audit || !Array.isArray(audit.rows) || !Array.isArray(audit.expansionReview?.candidates) ||
        !Number.isSafeInteger(audit.approvedSenderCount) || audit.approvedSenderCount < 1 ||
        !Number.isSafeInteger(audit.total) || audit.total !== audit.rows.length) return fail("Refresh the sender audit; a restricted sender list is required.");
    if (!Array.isArray(selectedEmails)) return fail("Select exact saved addresses.");
    const emails = [...new Set(selectedEmails.map(value=>typeof value==="string"?value.trim().toLowerCase():""))].sort();
    if (!emails.length) return fail("Select one or more candidates.");
    if (emails.length > 10) return fail("Select at most 10 addresses for this small pilot batch.");
    const eligible=new Set(audit.expansionReview.candidates.map(row=>row.email));
    const selected=new Set(emails);
    if (emails.some(email=>!email || !eligible.has(email) || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email))) return fail("The selection contains a held or unavailable address. Refresh the audit.");
    const rows=audit.rows.filter(row=>selected.has(row.contactEmail));
    if (emails.some(email=>!rows.some(row=>row.contactEmail===email)) ||
        rows.some(row=>row.status!=="not-approved" || row.domainPermitted!==true || row.internalContact!==false || row.consumerEmailContact!==false || row.contactPolicy!=="standard" || bvReportingReviewLane(row)!=="private-report-review")) return fail("A selected contact is no longer eligible. Refresh the audit.");
    const currentMatches=audit.rows.filter(row=>row.status==="approved-contact").length;
    const currentSenders=audit.approvedSenderCount;
    const linked=emails.map(email=>({email,positions:rows.filter(row=>row.contactEmail===email).map(row=>({company:row.company,entity:row.entity}))}));
    const sharedCount=linked.filter(item=>item.positions.length>1).length;
    const missing=rows.filter(row=>row.reportCoverage==="missing").length;
    const older=rows.filter(row=>row.reportCoverage==="older").length;
    const projectedMatches=currentMatches+rows.length;
    const projectedSenders=currentSenders+emails.length;
    const text=[
      "BV Intelligence — proposed sender expansion (review only)",
      "Add "+emails.length+" exact inbound monitoring addresses; retain existing senders and domain rules.",
      "Configured inbound sender allowlist: "+currentSenders+" → "+projectedSenders+" exact sender addresses.",
      "Saved position contact matches: "+currentMatches+" → "+projectedMatches+" of "+audit.total+" (projected, not proof of reports).",
      "Linked positions: "+rows.length+" ("+missing+" missing dated reports; "+older+" older than 90 days).",
      ...linked.map(item=>item.email+" — "+item.positions.map(position=>position.company+" / "+position.entity).join("; ")+(item.positions.length>1?" [verify all linked positions]":"")),
      "Verify sender identity and reporting relationship before explicit approval. No email delivery or live investment edits authorized; no sender settings changed."
    ].join("\n");
    return {ready:true,emails,currentSenders,projectedSenders,currentMatches,projectedMatches,total:audit.total,linkedCount:rows.length,sharedCount,missing,older,text};
  }

  // Only attach a basis to the cited number, never an adjacent sentence.
  function isCumulativeFact(fact, value = fact?.value) {
    if (fact?.evidenceStatus !== "verified") return false;
    const kind = /\b(patients|steps)\b/i.exec(fact.field || "")?.[1]?.toLowerCase();
    const amount = /^([\d,]+(?:\.\d+)?\s*m?)(?:\s+(patients|steps))?$/i.exec(String(value).trim());
    if (!kind || !amount || (amount[2] && amount[2].toLowerCase() !== kind)) return false;
    const clean = s => s.toLowerCase().replace(/[,*]/g,"").replace(/\s+/g," ").trim();
    const evidence = clean(String(fact.sourceEvidence || ""));
    const number = clean(amount[1]).replace(".", "\\.");
    const phrase = kind === "patients" ? "patients(?: treated(?: on rise&walk)?)?" : "steps(?: taken)?";
    return new RegExp("(?:^|[^\\d.\\-])"+number+" "+phrase+" (?:to date|cumulative)\\b").test(evidence);
  }

  function periodSummary(proposal) {
    const original = proposal.summary || "";
    if (proposal.status !== "pending" || !Array.isArray(proposal.extractedData?.facts)) return original;
    return original.replace(/\b(total (patients(?: treated)?|steps(?: taken)?)) \((Q[1-4] 20\d\d)\): ([\d,]+(?:\.\d+)?M?)(?: (patients|steps))?(?=[.;\n]|$)/gi,
      (line,label,metric,quarter,value,unit) => {
        const kind = metric.split(" ")[0].toLowerCase();
        const normalize = s => String(s).replace(/,/g,"").toLowerCase().trim();
        const matches = proposal.extractedData.facts.filter(f => f?.evidenceStatus === "verified" &&
          normalize(f.period) === normalize(quarter) && normalize(f.field).includes(kind) &&
          normalize(f.value).replace(/ (patients|steps)$/,"") === normalize(value));
        return (!unit || normalize(unit) === kind) && matches.length && matches.every(f => isCumulativeFact(f))
          ? line.replace("("+quarter+")","(cumulative through "+quarter+")") : line;
      });
  }

  function recoveryQuarter(sender, subject, body) {
    const id = /^Healing Innovations \| Q([1-4]) (20\d\d) Update(?: \(Confidential\))?$/i.exec(subject);
    if (!id || !/^\S+@healinginnovations\.com$/i.test(sender)) return null;
    const source = String(body).replace(/\*/g,"").replace(/\s+/g," ");
    const unique = regex => {
      const values = new Set(Array.from(source.matchAll(regex), m => Number(m[1].replace(/,/g,""))));
      return values.size === 1 ? [...values][0] : null;
    };
    const patients = unique(new RegExp("\\b([\\d,]+) (?:new )?patients treated in Q"+id[1]+"\\b","gi"));
    const total = unique(/\bTotal Patients\s*:\s*([\d,]+)\b/gi);
    if (![patients,total].every(Number.isSafeInteger)) return null;
    return {sender:sender.toLowerCase(),index:Number(id[2])*4+Number(id[1]),patients,total};
  }

  function recoveryNotes(rows) {
    return rows.map(row => {
      if (!row) return "Manual review required — no supported unambiguous patient counts.";
      const same = n => rows.filter(r => r?.index === n && r.sender === row.sender);
      const prior = same(row.index-1);
      const label = "Patients this quarter: "+row.patients+" • Cumulative: "+row.total+". ";
      if (same(row.index).length > 1 || prior.length > 1) return label+"Conflicting sources possible; compare manually.";
      if (!prior.length) return label+"No preceding quarter in batch.";
      const delta = row.total-prior[0].total;
      return label+"Change in cumulative count: "+delta+". "+
        (delta === row.patients ? "Counts reconcile." : "Check definitions: quarterly counts may include returning patients.");
    });
  }

  // Suggestions are restricted to visible coverage. Never populate identity,
  // eligibility, period or a staging fingerprint from these clues.
  // Review hints only. Never manufacture a holding, a preview or a staging key.
  function supplementalReview(result) {
    if (!["portfolio-report","inspection-hold"].includes(result?.attention?.kind)) return null;
    const subject=String(result.subject||"").trim();
    const healing=/^Healing Innovations\s*\|\s*(Q[12] 2026) Update(?: \(Confidential\))?$/i.exec(subject);
    const body=String(result.body?.text||result.originalBody?.text||"").slice(0,12000);
    const docs=(Array.isArray(result.attachments)?result.attachments:[])
      .filter(a=>a?.status==="Extracted" && /\.pdf$/i.test(a.name))
      .map(a=>String(a.name).slice(0,300)+" "+String(a.text||"").slice(0,12000));
    const caution=/\b(capital calls?|wire instructions?|drawdown|distribution notice|capital account|funding notice|payment instructions?)\b/i;
    if ([subject,body,...docs].some(s=>caution.test(s))) return null;
    if(healing && body.trim().length>=80) {
      const period=healing[1].toUpperCase();
      const checks=period==="Q2 2026" ?
        "Separate patients treated from new patients. Reconcile the cumulative change against Q1 before recording growth." :
        "Check revenue, gross margin and new versus cumulative patients. Separate units sold from units deployed.";
      return {key:"healing:"+period,label:"Healing Innovations • "+period,
        guidance:checks+" Compare the original email with saved and pending reports. Subject alone does not verify ownership."};
    }
    if(!/^(?:re:\s*)?(?:CV|Company Ventures) Fund II(?:-A)? Updates?$/i.test(subject) || docs.length!==1)return null;
    const pdf=docs[0].replace(/\s+/g," ");
    if(!/\b(?:CV|Company Ventures)\b/i.test(pdf) || !/\bFund II(?:-A)?\b/i.test(pdf) ||
       /\bFund (?:III|IV|I|V|\d+)\b/i.test(pdf))return null;
    const periods=new Set(Array.from(pdf.matchAll(/\bQ([1-4])[\s,/-]+(20\d\d)\b/gi),m=>"Q"+m[1]+" "+m[2]));
    for(const m of pdf.matchAll(/\b([1-4])Q(\d{2})\b/gi)) periods.add("Q"+m[1]+" 20"+m[2]);
    const period=periods.size===1?[...periods][0]:"";
    return {key:period?"cv:"+period:"",label:"Company Ventures • Fund II / II-A family • "+(period||"verify period"),
      guidance:"General commentary only. Verify the exact partnership and investor separately for valuations, capital calls and distributions. Gross fund performance is not the investor’s return."};
  }

  function historicalReviewGuide(result, coverage) {
    const kind=result?.attention?.kind;
    if (!["portfolio-report","portal-notice","inspection-hold"].includes(kind)) return null;
    const subject=String(result.subject||"").slice(0,500);
    if (/\b(?:capital call|funding notice|drawdown|wire instructions)\b/i.test(subject)) return null;
    const notice=[result.body?.text,result.originalBody?.text].map(v=>String(v||"").slice(0,12000)).join(" ");
    const portal=kind==="portal-notice" || (/\b(?:portal|intralinks|investorvision|viewpoint)\b/i.test(notice)
      && /\b(?:loaded|posted|available|uploaded|access the portal)\b/i.test(notice)
      && /\b(?:quarterly reports?|financial statements?|investor letters?|capital account statements?)\b/i.test(subject+" "+notice));
    const supplement=!portal && supplementalReview(result);
    if(supplement)return {portal:false,clues:[],guidance:supplement.guidance};
    if(kind==="inspection-hold" && !portal)return null;
    const normalize=v=>String(v||"").toLowerCase().replace(/[^a-z0-9]+/g," ").trim();
    const title=normalize(subject.replace(/^(?:(?:fw|fwd|re):\s*)+/i,""));
    const pdf=(Array.isArray(result.attachments)?result.attachments:[]).filter(a=>a?.status==="Extracted" && /\.pdf$/i.test(a.name))
      .map(a=>normalize(String(a.text||"").slice(0,12000)));
    const contains=(v,s)=>(" "+v+" ").includes(" "+s+" ");
    const words=title.split(" ");
    const clues=[];
    for(const position of coverage?.rows||[]) {
      const name=normalize(position.company);
      if(!position.entity || name.length<4 || /^(fund|capital|investments|partners|holdings|group)$/.test(name))continue;
      const acronym=/^([a-z]{3,5}) holdings(?: llc)?$/.exec(name)?.[1];
      let basis;
      if(pdf.some(v=>contains(v,name)))basis="name in extracted PDF";
      else if(contains(title,name))basis="name in subject";
      else if(acronym && words.length>=acronym.length && words.slice(0,acronym.length).map(w=>w[0]).join("")===acronym)
        basis="initials only — verify legal name";
      else if(name.split(" ").length>=3 && title.startsWith(name.split(" ").slice(0,2).join(" ")+" "))
        basis="partial name only — verify fund series";
      if(basis)clues.push(position.company+" • "+position.entity+" ("+basis+")");
    }
    const guidance=portal ? "Retrieve the underlying document from the trusted portal. Confirm the investor, fund series and period; a notice is not a statement." :
      clues.length>1 ? "Multiple possible positions. Verify the owner and vehicle against the investor statement." :
      "Check the legal name and owner against a statement or subscription agreement. A forward is not proof of ownership.";
    return {portal,clues:clues.slice(0,8),guidance};
  }

  function inspectedReport(result) {
    const supplement=supplementalReview(result);
    if(supplement && !result.recoveryPreview?.previewFingerprint && !result.investmentIdentity?.positions) {
      return {date:reportCalendarDate(result.receivedDateTime),subject:String(result.subject).slice(0,180),
        company:"",entity:"",period:"",reviewKey:supplement.key,
        hold:supplement.label+" — review only. "+(result.recoveryPreview?.reason || result.investmentIdentity?.reason || "No verified staging preview.")};
    }
    if(result?.attention?.kind==="inspection-hold" &&
       result.recoveryPreview?.status==="blocked" &&
       result.attention.label==="Abbreviated member report — inspect original and verify holding"){
      const identity=result.investmentIdentity;
      const matched=identity?.status==="candidate"&&identity.company&&["Lee Beaman","Beaman Ventures"].includes(identity.entity);
      return {date:reportCalendarDate(result.receivedDateTime),subject:String(result.subject||"Member report").slice(0,180),
        company:matched?identity.company:"",entity:matched?identity.entity:"",period:"",
        hold:String(result.recoveryPreview.reason||"Member report — inspection only").slice(0,240)};
    }
    if (result?.attention?.kind !== "portfolio-report") return null;
    const identity = result.investmentIdentity;
    const preview = result.recoveryPreview;
    const date = reportCalendarDate(result.receivedDateTime);
    const matched = identity?.status === "candidate" && identity.company && identity.entity;
    const consistent = matched && identity.company === preview?.company && identity.entity === preview?.entity;
    const period = consistent && typeof preview.period === "string" ? preview.period.trim() : "";
    const verifiedSource = consistent && period && preview.status === "preview-only" &&
      /^[a-f0-9]{64}$/.test(preview.previewFingerprint || "");
    return {
      date, subject:String(result.subject || "Untitled report").slice(0,180),
      company:matched ? identity.company : "",entity:matched ? identity.entity : "",period,
      hold:!matched ? String(identity?.reason || "Verify holding and entity").slice(0,240) : verifiedSource ? "" :
        String(preview?.status !== "preview-only" && preview?.reason || "Verify report and source identity").slice(0,240)
    };
  }

  const inspectionLabels=Object.freeze({
    "controlled-report":"Controlled report preview",
    "shared-issuer":"Shared issuer report",
    "portal":"Document availability notice",
    "funding":"Funding notice",
    "separate-document":"Separate document review",
    "report-needs-review":"Report needs source verification",
    "other":"Other correspondence / source review"
  });

  // A session inventory is not an approved report or an authorization to
  // stage. Never retain originals, amounts, raw source IDs, or recovery tokens.
  function sessionInspectionRow(result,coverage) {
    if(!/^[a-f0-9]{64}$/.test(result?.sourceReviewKey||"") || result.attachmentExcerpt)return null;
    const report=inspectedReport(result);
    const guide=historicalReviewGuide(result,coverage);
    const identity=result.investmentIdentity;
    const shared=identity?.status==="shared-report" && Array.isArray(identity.positions) ?
      identity.positions.filter(p=>typeof p?.company==="string"&&typeof p?.entity==="string").slice(0,20)
        .map(p=>({company:p.company,entity:p.entity})):null;
    const row=report||{company:"",entity:"",period:"",date:reportCalendarDate(result.receivedDateTime),
      subject:String(result.subject||"Untitled correspondence").slice(0,180),
      hold:String(result.recoveryPreview?.reason||identity?.reason||result.attention?.label||
        "Read-only correspondence — no controlled report preview").slice(0,240)};
    let category="other";
    if(result.attention?.kind==="funding-action")category="funding";
    else if(guide?.portal||result.attention?.kind==="portal-notice")category="portal";
    else if(shared?.length)category="shared-issuer";
    else if(result.attention?.kind==="inspection-hold")category="separate-document";
    else if(report && !row.hold && result.recoveryPreview?.status==="preview-only")category="controlled-report";
    else if(report||result.attention?.kind==="portfolio-report")category="report-needs-review";
    if(shared?.length){row.shared=shared;row.hold=String(identity.reason||"Shared issuer report — owner-specific figures not established").slice(0,240);}
    if(category!=="controlled-report"&&!row.hold)row.hold="Separate source verification required";
    if(row.hold&&guide)row.guide=guide;
    const types=new Set(),owners=new Set();
    for(const a of (Array.isArray(result.attachments)?result.attachments:[]).slice(0,20)){
      if(a?.status!=="Extracted")continue;
      for(const t of (Array.isArray(a.evidence?.scope?.types)?a.evidence.scope.types:[]))
        if(["Partner account","Financial statements","Issuer report","Investment summary or valuation"].includes(t))types.add(t);
      for(const o of (Array.isArray(a.evidence?.scope?.owners)?a.evidence.scope.owners:[]))
        if(["Lee Beaman","Beaman Ventures"].includes(o))owners.add(o);
    }
    return {...row,category,documentCues:{types:[...types],owners:[...owners]}};
  }

  // Keep only bounded scan metadata, never selection tokens, subjects or message IDs.
  function historicalWindowRow(result) {
    if(result?.source!=="historical-metadata-only"||!Array.isArray(result.messages))return null;
    const {fromDate,throughDate}=result.window||{};
    const day=value=>{
      if(typeof value!=="string"||!/^20\d{2}-\d{2}-\d{2}$/.test(value))return null;
      const ms=Date.parse(value+"T00:00:00Z");
      return Number.isFinite(ms)&&new Date(ms).toISOString().slice(0,10)===value?ms/86400000:null;
    };
    const from=day(fromDate),through=day(throughDate);
    if(from===null||through===null||through<from||through-from>=30||
      typeof result.scanLimitReached!=="boolean"||
      ![result.configuredSenderCount,result.scannedMessages,result.pagesScanned,result.messages.length].every(n=>Number.isSafeInteger(n)&&n>=0)||
      result.messages.length>result.scannedMessages)return null;
    return {fromDate,throughDate,from,through,partial:result.scanLimitReached,
      senderCount:result.configuredSenderCount,scanned:result.scannedMessages,pages:result.pagesScanned,candidates:result.messages.length};
  }
  function historicalWindowSummary(rows) {
    const unique=new Map();
    for(const row of rows)unique.set(row.fromDate+"|"+row.throughDate,row);
    const windows=[...unique.values()].sort((a,b)=>b.from-a.from||b.through-a.through);
    const finishedDays=new Set(),partialDays=new Set();
    for(const row of windows)for(let n=row.from;n<=row.through;n++)
      (row.partial?partialDays:finishedDays).add(n);
    for(const n of finishedDays)partialDays.delete(n);
    return {windows,finished:windows.filter(r=>!r.partial).length,partial:windows.filter(r=>r.partial).length,
      finishedDays:finishedDays.size,partialOnlyDays:partialDays.size,zeroCandidates:windows.filter(r=>!r.partial&&!r.candidates).length};
  }
  function formatHistoricalWindowSummary(rows) {
    const s=historicalWindowSummary(rows);
    return ["HISTORICAL DATE WINDOW REVIEW — SESSION ONLY",
      s.windows.length+" distinct date ranges; "+s.finished+" bounded scans finished; "+s.partial+" partial scans.",
      s.finishedDays+" distinct calendar days in finished bounded scans; "+s.partialOnlyDays+" partial-only calendar days.",
      s.zeroCandidates+" finished ranges with zero eligible candidates. No candidates does not mean no reports exist.",
      "Scan counts are snapshots of the configured folder and sender scope at each scan. Overlapping candidate and metadata counts must not be summed. Finished scans do not establish complete email or portfolio coverage.",
      ...s.windows.map(r=>r.fromDate+" through "+r.throughDate+" Central | "+(r.partial?"PARTIAL — narrow and rescan":"Bounded scan finished")+" | "+r.senderCount+" configured addresses | "+r.pages+" pages | "+r.scanned+" metadata rows | "+r.candidates+" eligible candidates"),
      "Session only; no saved records, addresses, subjects, identifiers, tokens, attachments or financial excerpts."].join("\n");
  }

  // The all-sender review uses one non-overlapping Central calendar day per
  // bounded preview. Exclude today because it has not finished yet. This plan
  // is a session-only inventory, not proof of mailbox or portfolio coverage.
  function businessInboxHistoryPlan(today) {
    if(typeof today!=="string" || !/^20\d{2}-\d{2}-\d{2}$/.test(today))return null;
    const end=Date.parse(today+"T00:00:00Z");
    if(!Number.isFinite(end)||new Date(end).toISOString().slice(0,10)!==today)return null;
    const days=Array.from({length:90},(_,i)=>new Date(end-(i+1)*86400000).toISOString().slice(0,10));
    return {fromDate:days[89],throughDate:days[0],days};
  }
  function businessInboxHistoryRow(result,day) {
    if(!result || result.window?.fromDate!==day || result.window?.throughDate!==day ||
       typeof result.partial!=="boolean" || !Array.isArray(result.rows) || !Array.isArray(result.opportunityRows))return null;
    const c=result.opportunityCounts||{};
    if(![result.scanned,result.pages,result.distinctMessages,result.duplicateCount,result.matched,c.total,c.unreviewed,c.priorSource,c.repeated].every(n=>Number.isSafeInteger(n)&&n>=0)||
       result.pages<1||result.pages>4||result.scanned>result.pages*25||result.distinctMessages+result.duplicateCount>result.scanned||
       result.matched!==result.rows.length||result.matched>result.distinctMessages||c.total!==result.opportunityRows.length||c.total>result.distinctMessages||
       c.total!==c.unreviewed+c.priorSource+c.repeated)return null;
    const categories={"no-recorded-source-proposal":0,"prior-source":0,"repeated-in-preview":0};
    for(const row of result.opportunityRows){
      if(!Object.prototype.hasOwnProperty.call(categories,row?.sourceReview))return null;
      categories[row.sourceReview]++;
    }
    if(categories["no-recorded-source-proposal"]!==c.unreviewed||categories["prior-source"]!==c.priorSource||categories["repeated-in-preview"]!==c.repeated)return null;
    return {day,partial:result.partial,scanned:result.scanned,matched:result.matched,cues:c.total,unrecorded:c.unreviewed,prior:c.priorSource,repeated:c.repeated};
  }
  function businessInboxHistoryProgress(plan,rows) {
    if(!plan||!Array.isArray(plan.days)||plan.days.length!==90||!Array.isArray(rows))return null;
    const latest=new Map();
    for(const row of rows){
      if(!plan.days.includes(row?.day)||typeof row.partial!=="boolean"||
         ![row.scanned,row.matched,row.cues,row.unrecorded,row.prior,row.repeated].every(n=>Number.isSafeInteger(n)&&n>=0)||
         row.scanned>100||row.matched>row.scanned||row.cues>row.scanned||row.cues!==row.unrecorded+row.prior+row.repeated)return null;
      // Never replace a finished day with a partial rescan.
      if(!latest.has(row.day)||latest.get(row.day).partial||!row.partial)latest.set(row.day,row);
    }
    const ordered=plan.days.filter(day=>latest.has(day)).map(day=>latest.get(day));
    return {days:ordered,finished:ordered.filter(r=>!r.partial).length,partial:ordered.filter(r=>r.partial).length,
      unscanned:plan.days.length-ordered.length,scanned:ordered.reduce((n,r)=>n+r.scanned,0),matched:ordered.reduce((n,r)=>n+r.matched,0),
      cues:ordered.reduce((n,r)=>n+r.cues,0),unrecorded:ordered.reduce((n,r)=>n+r.unrecorded,0),
      nextDays:plan.days.filter(day=>!latest.has(day)).slice(0,7)};
  }

  // Plan the next bounded read-only preview; this is not mailbox or report coverage.
  // Only same-count, latest exact-range snapshots may reduce the planning gap.
  function historicalRecoveryWindowPlan(rows,fromDate,throughDate,today,senderCount) {
    const day=value=>{
      if(typeof value!=="string"||!/^20\d{2}-\d{2}-\d{2}$/.test(value))return null;
      const ms=Date.parse(value+"T00:00:00Z");
      return Number.isFinite(ms)&&new Date(ms).toISOString().slice(0,10)===value?ms/86400000:null;
    };
    const date=n=>new Date(n*86400000).toISOString().slice(0,10);
    const start=day(fromDate),end=day(throughDate),current=day(today);
    if(!Array.isArray(rows)||rows.length>11000||start===null||end===null||current===null||
       start<current-365||end>current||end<start||
       !Number.isSafeInteger(senderCount)||senderCount<1)return null;
    const latest=new Map();
    for(const row of rows){
      const a=day(row?.fromDate),b=day(row?.throughDate);
      if(a===null||b===null||row.from!==a||row.through!==b||b<a||b-a>=30||
         typeof row.partial!=="boolean"||!Number.isSafeInteger(row.senderCount)||row.senderCount<0)return null;
      latest.set(row.fromDate+"|"+row.throughDate,row);
    }
    const finished=new Set(),partial=new Map();
    let differentCount=0;
    for(const row of latest.values()){
      if(row.senderCount!==senderCount){differentCount++;continue;}
      for(let n=Math.max(start,row.from);n<=Math.min(end,row.through);n++){
        if(row.partial)partial.set(n,Math.min(partial.get(n)??Infinity,row.through-row.from+1));
        else finished.add(n);
      }
    }
    const days={finished:0,partial:0,unscanned:0,limited:0},suggestions=[];
    let run=null;
    const flush=()=>{if(run){suggestions.push({fromDate:date(run.low),throughDate:date(run.high),kind:run.kind});run=null;}};
    // Prefer narrow retries of unresolved partial dates; never suggest looping
    // on a single-day scan which has already hit the connector limit.
    for(let n=end;n>=start;n--){
      const length=partial.get(n);
      const kind=finished.has(n)?"finished":length===1?"limited":length?"partial":"unscanned";
      days[kind]++;
      if(kind==="finished"||kind==="limited"){flush();continue;}
      const max=kind==="partial"?(length<=3?1:3):7;
      if(!run||run.kind!==kind||run.max!==max||run.high-n+1>max){flush();run={kind,high:n,low:n,max};}
      else run.low=n;
    }
    flush();
    suggestions.sort((a,b)=>(a.kind==="partial"?0:1)-(b.kind==="partial"?0:1)||b.throughDate.localeCompare(a.throughDate));
    const limitedDates=[];
    for(let n=end;n>=start;n--)if(!finished.has(n)&&partial.get(n)===1)limitedDates.push(date(n));
    return {fromDate,throughDate,senderCount,targetDays:end-start+1,days,differentCount,suggestions,limitedDates};
  }

  function sessionInspectionSummary(rows) {
    const reviewed=reviewInspections(rows);
    const counts=Object.fromEntries(Object.keys(inspectionLabels).map(k=>[k,0]));
    for(const r of reviewed)counts[Object.hasOwn(inspectionLabels,r.category)?r.category:"other"]++;
    return {total:reviewed.length,ready:reviewed.filter(r=>r.category==="controlled-report"&&!r.hold).length,
      groups:Object.entries(counts).filter(([,count])=>count>0).map(([category,count])=>({category,count,label:inspectionLabels[category]}))};
  }
  function formatSessionInspectionSummary(rows){
    const summary=sessionInspectionSummary(rows);
    const lines=["HISTORICAL SOURCE REVIEW — SESSION ONLY","Read-only metadata summary; not approved reporting, verified ownership, or complete mailbox coverage.",
      summary.total+" inspected sources; "+summary.ready+" unheld controlled report previews.",
      ...summary.groups.map(g=>g.label+": "+g.count),"","SOURCE REVIEW ENTRIES"];
    for(const row of reviewInspections(rows)){
      const category=Object.hasOwn(inspectionLabels,row.category)?inspectionLabels[row.category]:inspectionLabels.other;
      const positions=row.shared?.length?row.shared.map(p=>p.company+" / "+p.entity).join("; "):
        row.company&&row.entity?row.company+" / "+row.entity:"No unique holding established";
      const period=/^Q[1-4] 20\d{2}$/.test(row.period||"")?" | "+row.period:"";
      const owners=(row.documentCues?.owners||[]).filter(o=>["Lee Beaman","Beaman Ventures"].includes(o));
      lines.push((row.date||"Date unavailable")+" | "+category+" | "+positions+period+
        (row.hold?" | Review required":" | Unheld preview")+(owners.length?" | Unverified owner-name cues: "+owners.join(", "):""));
    }
    lines.push("Original subjects, sender addresses, filenames, message IDs, review keys, selection tokens and financial excerpts omitted. Reinspect the original before taking any action.");
    return lines.join("\n");
  }

  function reviewInspections(rows) {
    const keys = rows.map(r => r.reviewKey ? "hint:"+r.reviewKey : r.company && r.entity && r.period ?
      JSON.stringify([r.company,r.entity,r.period].map(s=>s.trim().toLowerCase().replace(/\s+/g," "))) : null);
    return rows.map((r,i) => ({
      ...r, hold:keys[i] && keys.indexOf(keys[i]) !== keys.lastIndexOf(keys[i])
        ? (r.reviewKey ? "Possible duplicate — compare originals. "+r.hold : "Multiple sources for the same holding and period — compare originals") : r.hold
    })).sort((a,b)=>Number(!!a.hold)-Number(!!b.hold) || a.company.localeCompare(b.company) ||
      a.entity.localeCompare(b.entity) || String(b.date).localeCompare(String(a.date)));
  }

  function recoveryPlan(inspections,coverage) {
    if (!Array.isArray(coverage?.rows)) return null;
    const key = row => JSON.stringify([row.entity,row.company].map(v=>String(v||"").trim().toLowerCase()));
    const positions = new Map();
    for (const position of coverage.rows) {
      const id=key(position);
      positions.set(id,positions.has(id)?null:position);
    }
    const groups=new Map();
    let unmatched=0;
    const links=reviewInspections(inspections).flatMap(row=>row.shared?.length ?
      row.shared.map(p=>({...row,company:p.company,entity:p.entity,period:"",hold:"Shared report — owner figures not established"})) : [row]);
    for(const row of links) {
      const id=key(row),position=positions.get(id);
      if(!position || !row.company || !row.entity) { unmatched++; continue; }
      if(!groups.has(id)) groups.set(id,{company:position.company,entity:position.entity,
        date:position.date,coverage:position.coverage,periods:new Set(),held:0});
      const group=groups.get(id);
      const quarter=/^Q([1-4]) (20\d\d)$/.exec(row.period);
      if(row.hold || !quarter) {group.held++;continue;}
      group.periods.add(Number(quarter[2])*4+Number(quarter[1])-1);
    }
    const label=n=>"Q"+(n%4+1)+" "+Math.floor(n/4);
    const rank={missing:0,older:1,recent:2};
    const reviewed=[...groups.values()].map(group=>{
      const periods=[...group.periods].sort((a,b)=>a-b);
      const gaps=[];
      for(let n=periods[0]+1;n<periods.at(-1);n++)if(!group.periods.has(n))gaps.push(label(n));
      return {...group,periods:periods.map(label),gaps};
    }).sort((a,b)=>rank[a.coverage]-rank[b.coverage] || a.company.localeCompare(b.company) || a.entity.localeCompare(b.entity));
    const outstanding=coverage.rows.filter(p=>["missing","older"].includes(p.coverage) && !groups.get(key(p))?.periods.size);
    return {reviewed,unmatched,outstanding};
  }

  const api = {
    historicalReviewGuide,
    sessionInspectionRow, sessionInspectionSummary, formatSessionInspectionSummary,
    historicalWindowRow, historicalWindowSummary, formatHistoricalWindowSummary, historicalRecoveryWindowPlan,
    businessInboxHistoryPlan, businessInboxHistoryRow, businessInboxHistoryProgress,
    recoveryPlan,
    inspectedReport, reviewInspections,
    recoveryQuarter, recoveryNotes, periodSummary, isCumulativeFact,
    buildBvSenderExpansionPacket,
    buildUserFacingWarnings,
    dealClaimLabel,
    formatAiUpdateProposalSummary,
    formatDealClaimItem,
    formatDealClaimValue,
    getDisplayDealClaimItems,
    getReportUpdatesEmptyMessage,
    reportCalendarDate,
    latestInvestorReport,
    savedInvestorReportHighlights,
    formatReportDateTime,
    formatReportMetadata,
    formatReportedMetricValue,
    reportSourceUrl,
    getItemValue,
    isActionable,
    isHighRiskNumeric,
    isVerified,
    normalizeAiUpdateProposalCounts,
    selectAiUpdateInboxProposals,
    buildBvIntelligenceStatus,
    buildBvDailyBrief,
    buildBvRecentProposalActivity,
    bvDecisionDocumentTitle, bvDecisionDocumentSource, bvOpportunityTitle, buildBvPipelineReview,
    bvInboxDiscoveryOfferingTitle, bvInboxDiscoveryResearchTitle, bvInboxDiscoveryTitleCaution, bvInboxDiscoveryProposalCaution,
    buildBvPortfolioCoverage,
    buildBvPublicStockReporting,
    bvReportingReviewLane,
    buildBvReportingReviewQueue,
    buildBvPendingEvidenceReview,
    buildBvRecoveryWorklist,
    buildBvFollowUpQueue,
    buildBvConsolidatedBrief,
    formatBvConsolidatedBriefText,
    normalizeClosedFundraisingNarrative,
    sanitizeForActionableView,
    shouldRefreshInvestmentsAfterAiProposalAction,
    warningMessage
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  }
  root.AiUpdateSafety = api;
})(typeof window !== "undefined" ? window : globalThis);
