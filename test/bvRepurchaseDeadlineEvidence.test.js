const test = require("node:test");
const assert = require("node:assert/strict");
const { normalizeAnalysisResult, _test } = require("../services/aiUpdateAnalysisService");
const { finalizeAnalysisForResponse } = require("../services/aiUpdateSafetyBoundary");
const { inferRepurchaseDeadlineDevelopments } = _test;
const clause = "The Issuer hereby extends the period during which the Holder may exercise the repurchase right under the prior arrangement. The Holder's exercise period is extended through June 30, 2028.";
const single = "The Investor's repurchase right exercise period is hereby extended through June 30, 2028.";
test("repurchase extension requires the operative clause and adjacent exact date", () => {
  const [development] = inferRepurchaseDeadlineDevelopments("Header. " + clause + " All other provisions remain unchanged.");
  assert.equal(development.summary, "Source states repurchase-right exercise period extended through June 30, 2028.");
  assert.equal(development.evidenceStatus,"verified");
  assert.ok(clause.includes(development.sourceEvidence));
  assert.equal(development.verification.matchedNumericText,"June 30, 2028");
  assert.equal(inferRepurchaseDeadlineDevelopments(single).length,1);
});
test("deadline evidence retains page provenance and does not join independent pages", () => {
  const [development] = inferRepurchaseDeadlineDevelopments("",[{pageNumber:2,text:clause}]);
  assert.equal(development.sourcePage,2);
  const sentences=clause.split(". ");
  assert.deepEqual(inferRepurchaseDeadlineDevelopments("",[{pageNumber:1,text:sentences[0]+"."},{pageNumber:2,text:sentences[1]}]),[]);
});
test("no verified deadline from drafts, conditional language, unrelated dates, impossible dates or conflicts", () => {
  const rejected = [
    "DRAFT "+clause,
    "Subject to execution. "+clause,
    "For discussion only. "+single,
    "The Company may extend the repurchase period. June 30, 2028.",
    "The parties discussed the repurchase rights. The meeting is June 30, 2028.",
    single.replace("June 30","February 30"),
    clause+" "+single.replace("June 30","July 31"),
    "If approved, "+single,
    single.replace("through","until")
  ];
  for (const text of rejected) assert.deepEqual(inferRepurchaseDeadlineDevelopments(text),[],text);
});
test("source-backed deadline survives the normal evidence safety boundary without financial field changes", () => {
  const analysis=normalizeAnalysisResult({raw:{},investments:[],entities:[],normalizeEntityName:x=>x,sourceText:clause});
  const final=finalizeAnalysisForResponse(analysis);
  assert.equal(final.materialDevelopments.length,1);
  assert.equal(final.materialDevelopments[0].evidenceStatus,"verified");
  assert.equal(final.proposedChanges.length,0);
  assert.equal(final.extractedFacts.length,0);
});
