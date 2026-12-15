const test = require("node:test");
const assert = require("node:assert/strict");
const { isMaterialPortfolioCorrespondence, evaluateEmailRelevance } = require("../services/bvIntelligenceAgent");
const { createNewDealAnalysisService } = require("../services/newDealAnalysisService");

const positives = [
  ["Re: Accountant", "Our line of credit was increased by $50,000."],
  ["Re: Accountant", "The LOC balance is due next month."],
  ["Accounting", "The loan matures on Friday."],
  ["Extension Agreement", "The term loan was extended."],
  ["Loan extension", "The bridge loan extension was approved."],
  ["Credit facility", "The credit facility interest rate is now 8%."],
  ["Line of credit", "Our line of credit will renew this quarter."],
  ["LOC", "The LOC draw was funded."],
  ["Debt update", "Outstanding debt was reduced by $10,000."],
  ["Financing update", "The secured loan is now outstanding."],
  ["Loan update", "The loan payment has been made."],
  ["Re: Re: Accountant", "The LOC was amended yesterday."],
  ["Credit facility", "The facility is under review. The credit line expires next week."],
  ["Loan extension", "We signed the loan extension yesterday."],
  ["Re: Line of credit", "We repaid the line of credit."],
  ["Debt update", "The promissory note was executed."],
  ["Financing update", "Our bridge loan is due next month."],
  ["LOC", "The LOC was drawn last week."],
  ["Loan update", "The loan covenant was amended."],
  ["Extension Agreement", "The note maturity was extended."]
];
const negatives = [
  ["Re: Accountant", "Thanks for connecting us. We can meet Tuesday."],
  ["Re: Accountant", "Who is the accountant?"],
  ["Accounting", "I will send the bookkeeping contact."],
  ["Extension Agreement", "Thanks for the email."],
  ["Loan extension", "Let's discuss a loan."],
  ["Credit facility", "Could we talk about the credit facility?"],
  ["Line of credit", "What is a line of credit?"],
  ["LOC", "Let me know when to call."],
  ["Debt update", "We have a question about outstanding debt."],
  ["Financing update", "Can you introduce us to another company with a loan due?"],
  ["Loan update", "A new investment offers a loan with $50,000 outstanding."],
  ["Re: Re: Accountant", "I will review the paperwork."],
  ["Credit facility", "The credit line needs renewal. Forwarded message"],
  ["Fwd: Loan extension", "The loan extension was approved."],
  ["Introduction – Founder", "The LOC is due next week."],
  ["Two opportunities", "The term loan is due soon."],
  ["Financing update", "We are investing in another company. The loan matures soon."],
  ["LOC", "The LOC is available for discussion."],
  ["Loan update", "The loan is an option."],
  ["Extension Agreement", "The loan is due soon.\nFrom: A third-party contact"]
];
for (const [i, [subject, emailBodyText]] of positives.entries()) {
  test("material financing fixture " + (i + 1), () => {
    assert.equal(isMaterialPortfolioCorrespondence({subject, emailBodyText}), true);
  });
}
for (const [i, [subject, emailBodyText]] of negatives.entries()) {
  test("non-shortcut fixture " + (i + 1), () => {
    assert.equal(isMaterialPortfolioCorrespondence({subject,emailBodyText}), false);
  });
}
test("material generic-subject correspondence routes to full analysis, not new-deal extraction", async () => {
  const body = "Our line of credit was extended by six months.";
  const service = createNewDealAnalysisService({callModel: async () => { throw Error("must not invoke decomposition"); }});
  const [item] = await service.analyzePotentialNewDeals({
    source: {subject:"Re: Accountant",sender:"finance@cedarrobotics.example",emailBodyText:body,sourceText:body,attachments:[]},
    investments:[{id:"cedar",company:"Cedar Robotics",entity:"Example Ventures"}]
  });
  assert.equal(item.result.route,"existing-investment");
  assert.equal(item.result.matchResult.best.investmentId,"cedar");
  assert.equal(item.result.analysis,null);
  assert.equal(item.source.sourceText,body);
});
test("attachment, house-domain, unknown issuer and competing holdings stay on normal analysis path", async () => {
  const body="The LOC balance is due next month.";
  const source={subject:"Re: Accountant",sender:"finance@cedarrobotics.example",emailBodyText:body,sourceText:body,attachments:[]};
  const holding={id:"cedar",company:"Cedar Robotics",entity:"Example Ventures"};
  for (const input of [
    {source:{...source,hasAttachments:true},investments:[holding]},
    {source:{...source,filename:"loan.pdf"},investments:[holding]},
    {source,investments:[holding,{...holding,id:"other",entity:"Other Ventures"}]},
    {source:{...source,sender:"finance@unknown.example"},investments:[holding]},
    {source,investments:[holding],houseDomains:["cedarrobotics.example"]}
  ]) {
    const service=createNewDealAnalysisService({houseDomains:input.houseDomains,callModel:async()=>{throw Error("normal decomposition");}});
    await assert.rejects(service.analyzePotentialNewDeals(input),/normal decomposition/);
  }
});
test("routine direct introduction does not need an explicit calendar request", () => {
  const body="Thanks for the introduction! Great to meet you.";
  assert.equal(evaluateEmailRelevance({message:{subject:"Re: Introduction – Founder",body},bodyText:body}).decision,"routine-correspondence");
  const material="Thanks for the introduction! Great to meet you. We are raising $2M.";
  assert.equal(evaluateEmailRelevance({message:{subject:"Re: Introduction – Founder",body:material},bodyText:material}).decision,"analyze");
});
