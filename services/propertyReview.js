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
