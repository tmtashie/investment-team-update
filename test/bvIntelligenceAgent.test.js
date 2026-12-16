const test = require("node:test");
const assert = require("node:assert/strict");
const { evaluateEmailRelevance, createBvIntelligenceAgent } = require("../services/bvIntelligenceAgent");
const routine = "Hi Tyler, appreciate the intro. Great to connect. Would you have availability to connect on January 6th? I run a robotics company and a small nonprofit.";
const message = { subject: "Re: Introduction – Person A & Person B", body: routine };
test("ordinary introduction reply is skipped before AI decomposition", () => {
  assert.equal(evaluateEmailRelevance({ message, bodyText: routine }).decision, "routine-correspondence");
});
for (const signal of [
  "We secured a new commercial contract.", "We are raising a seed round.", "Our line of credit expires next month.",
  "We are offering a 12% bridge loan.", "$700K is committed.", "We signed an extension agreement.",
  "We sold 8 units.", "There is an investment opportunity.", "Revenue increased.", "The board approved the next milestone."
]) {
  test("introduction with material evidence stays in analysis: " + signal, () => {
    assert.equal(evaluateEmailRelevance({ message, bodyText: routine + " " + signal }).decision, "analyze");
  });
}
for (const extra of [{hasAttachments:true},{attachments:[{}]},{pdfAttachments:[{}]},{unresolvedAttachments:[{}]},{skippedAttachments:[{}]},{body:""},{subject:"Fwd: Introduction – Person A & Person B"},{subject:"Re: Quarterly update"}]) {
  test("source scope guard: " + JSON.stringify(extra), () => {
    assert.equal(evaluateEmailRelevance({ message:{...message,...extra}, bodyText:routine }).decision, "analyze");
  });
}
test("ambiguous introduction without scheduling must still be analyzed", () => {
  assert.equal(evaluateEmailRelevance({message,bodyText:"Thank you for the introduction. We have news to discuss."}).decision,"analyze");
});
test("agent delegates manual, scheduled and reanalysis paths without giving itself approval powers", async () => {
  const calls=[];
  const intakeService=Object.fromEntries(["checkForNewEmails","previewEmails","reanalyzeMessage"].map(key=>[key, async options=>{calls.push([key,options]);return key;}]));
  const agent=createBvIntelligenceAgent({intakeService});
  const user={email:"editor@example.test"};
  await agent.runIntake({user});
  await agent.runIntake({user,since:"2026-12-14"});
  await agent.previewIntake({user});
  await agent.reanalyzeSource({user,graphMessageId:"id"});
  assert.deepEqual(calls.map(x=>x[0]),["checkForNewEmails","checkForNewEmails","previewEmails","reanalyzeMessage"]);
  assert.equal(agent.approveProposal,undefined);
  assert.equal(agent.writeInvestment,undefined);
});

test("a routine reply with wrapped generic security links and explicitly quoted thread is skipped", () => {
  const redirect = "https://urldefense.proofpoint.com/v2/url?u=" + "A".repeat(900) + "\n" + "B".repeat(500);
  const body = routine.replace("robotics company", "[robotics\ncompany](" + redirect + ")") +
    "\n\nOn Mon, Jan 1, 2026 at 9:00 AM Person A\n<person@example.test> wrote:\n\n> We have investment opportunities to discuss.";
  assert.equal(evaluateEmailRelevance({ message: { ...message, body }, bodyText: body }).decision, "routine-correspondence");
});
test("a real financing link remains in the analysis path", () => {
  const body = routine + "\nHere is the [investment deck](https://urldefense.proofpoint.com/v2/url?u=" + "A".repeat(1300) + ").";
  assert.equal(evaluateEmailRelevance({ message: { ...message, body }, bodyText: body }).decision, "analyze");
});
test("an actual update in the current reply is not hidden by link normalization", () => {
  const body = routine + "\nWe signed a new commercial contract.\nOn Mon, Jan 1, 2026 at 9:00 AM Person A\n<person@example.test> wrote:\n> Thanks.";
  assert.equal(evaluateEmailRelevance({ message: { ...message, body }, bodyText: body }).decision, "analyze");
});
test("unquoted content following a reply-like header is preserved for analysis", () => {
  const body = routine + "\nOn Mon, Jan 1, 2026 at 9:00 AM Person A\n<person@example.test> wrote:\nWe are seeking investment.";
  assert.equal(evaluateEmailRelevance({ message: { ...message, body }, bodyText: body }).decision, "analyze");
});
test("attachments still require analysis for a routine reply with a generic tracked link", () => {
  const body = routine + "\n[website](https://urldefense.proofpoint.com/v2/url?u=" + "A".repeat(1300) + ")";
  assert.equal(evaluateEmailRelevance({ message: { ...message, body, hasAttachments: true }, bodyText: body }).decision, "analyze");
});

test("unquoted addendum after an explicitly quoted reply remains analyzable", () => {
  const body = routine + "\nOn Mon, Jan 1, 2026 at 9:00 AM Person A\n<person@example.test> wrote:\n> Thanks.\n\nOne more thing: we are raising capital.";
  assert.equal(evaluateEmailRelevance({ message: { ...message, body }, bodyText: body }).decision, "analyze");
});
