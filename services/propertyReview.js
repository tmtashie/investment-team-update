"use strict";
// Metadata triage only. No routing permission or inferred ownership.
function propertyReview(sender,subject){
  if(typeof sender!=="string"||sender.trim().toLowerCase()!=="mickey.parks@parkingmgt.com"||typeof subject!=="string")return null;
  const addresses=subject.match(/\b\d{3,5}\s+[a-z]+/gi)||[];
  const target=addresses.some(s=>/^1500\s+demonbreun$/i.test(s));
  if(!target)return null;
  if(addresses.length!==1||/mcgavock|\band\b|&|\bother\b/i.test(subject))return "hold-mixed";
  return "inspect-only";
}
module.exports={propertyReview};

// Historical preview and general recovery only. Never grant a route or
// alter automatic intake. A notice isn't evidence of a financial result.
function inspectionHold(message){
  const property=propertyReview(message.sender,message.subject);
  if(property)return property==="hold-mixed"?"Multiple properties — separate statements before attribution":"Parcel statement — verify ownership before attribution";
  if(/\b(?:capital (?:account )?statements?|quarterly reports?|financial statements?)\b/i.test(message.subject||"") &&
    !message.hasAttachments && !message.pdfAttachments?.length)
    return "Possible portal notice — obtain the underlying statement";
  return "";
}
module.exports.inspectionHold=inspectionHold;
