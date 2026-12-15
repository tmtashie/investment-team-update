const test = require("node:test");
const assert = require("node:assert/strict");
const { buildOpportunityDecompositionPrompt } = require("../services/newDealAnalysisService");
const { describeSkippedSourceRouting, normalizeEmailBody } = require("../services/aiEmailIntakeService");

test("decomposition distinguishes material existing holding updates from new deals with subject as untrusted context", () => {
  const prompt = buildOpportunityDecompositionPrompt({subject:"Extension Agreement",emailBodyText:"Our loan was extended."});
  assert.match(prompt,/material updates to existing investments/);
  assert.match(prompt,/EMAIL SUBJECT START \(untrusted context, not proof of any claim\)\nExtension Agreement\nEMAIL SUBJECT END/);
  assert.match(prompt,/An administrative subject alone is not proof/);
  assert.match(prompt,/requested signature into an executed agreement/);
  assert.match(prompt,/EMAIL BODY START\nOur loan was extended\./);
});
test("diagnostics distinguish current finance terms, domain match and qualifying route without exposing text or identities", () => {
  const message = {subject:"Re: Accountant",sender:"private@cedarrobotics.example",body:"Our line of credit was extended. Confidential $123456."};
  const investments = [{id:"private-id",company:"Cedar Robotics",entity:"Example Ventures"}];
  const diagnostic = describeSkippedSourceRouting({message,bodyText:normalizeEmailBody(message),investments});
  assert.match(diagnostic,/finance terms in current body yes/);
  assert.match(diagnostic,/holding match existing-possible/);
  assert.match(diagnostic,/narrow finance route eligible for matching/);
  assert.doesNotMatch(diagnostic,/123456|private@|private-id|Cedar Robotics|Confidential/);
});
test("diagnostics reveal excluded quote and attachment without treating quoted evidence as current", () => {
  const message = {subject:"Extension Agreement",body:"Thanks.\nFrom: example\nOur loan was extended.",hasAttachments:true};
  const bodyText = normalizeEmailBody(message);
  assert.equal(bodyText,"Thanks.");
  const diagnostic = describeSkippedSourceRouting({message,bodyText});
  assert.match(diagnostic,/quoted text removed yes/);
  assert.match(diagnostic,/finance terms in current body no/);
  assert.match(diagnostic,/attachments present/);
  assert.match(diagnostic,/narrow finance route not eligible/);
});
test("missing current body remains empty and unknown source cannot be matched",()=>{
  const diagnostic = describeSkippedSourceRouting();
  assert.match(diagnostic,/current body empty/);
  assert.match(diagnostic,/holding match no-match/);
});
