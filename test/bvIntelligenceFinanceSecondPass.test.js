const test = require("node:test");
const assert = require("node:assert/strict");
const { isFinanceReviewCandidate, isMaterialPortfolioCorrespondence } = require("../services/bvIntelligenceAgent");
const { createNewDealAnalysisService } = require("../services/newDealAnalysisService");
const { buildAnalysisPrompt } = require("../services/aiUpdateAnalysisService");
const { describeSkippedAnalysisCoverage } = require("../services/aiEmailIntakeService");

const holding = {id:"cedar",company:"Cedar Robotics",entity:"Example Ventures"};
const source = {subject:"Re: Accountant",sender:"finance@cedarrobotics.example",emailBodyText:"Thanks for the introduction. We should also discuss our line of credit.",sourceText:"Thanks for the introduction. We should also discuss our line of credit.",attachments:[]};
const classifier = () => createNewDealAnalysisService({callModel:async()=>({opportunities:[],isPotentialNewDeal:false})});
test("finance review after model decline is not the strict direct match shortcut", async()=>{
  assert.equal(isMaterialPortfolioCorrespondence(source),false);
  assert.equal(isFinanceReviewCandidate(source),true);
  const [result] = await classifier().analyzePotentialNewDeals({source,investments:[holding]});
  assert.equal(result.result.route,"existing-investment");
  assert.equal(result.result.matchResult.best.investmentId,"cedar");
  assert.equal(result.result.analysis,null);
  assert.equal(result.source.sourceText,source.emailBodyText);
});
test("administrative reply, untrusted forwarding, attachment and third-party deal cannot use finance fallback",async()=>{
  for(const input of [
    {...source,emailBodyText:"Thanks for introducing an accountant.",sourceText:"Thanks for introducing an accountant."},
    {...source,subject:"Fwd: Accountant"},
    {...source,hasAttachments:true},
    {...source,emailBodyText:"A new investment offers a line of credit."},
    {...source,emailBodyText:"Our line of credit.\nFrom: another email"}
  ]){
    assert.equal(isFinanceReviewCandidate(input),false);
  }
  for(const [candidate, investments] of [
    [{...source,sender:"finance@unknown.example"},[holding]],
    [source,[holding,{...holding,id:"other",entity:"Other Ventures"}]]
  ]){
    const [result] = await classifier().analyzePotentialNewDeals({source:candidate,investments});
    assert.notEqual(result.result.route,"existing-investment");
  }
});
test("a real new-deal classification is not overridden by fallback",async()=>{
  const service=createNewDealAnalysisService({callModel:async()=>({opportunities:[],isPotentialNewDeal:true})});
  const [result]=await service.analyzePotentialNewDeals({source,investments:[holding]});
  assert.equal(result.result.route,"new-deal");
});
test("full analysis requests evidence of agreement status without falsely asserting execution",()=>{
  const prompt=buildAnalysisPrompt({source:{sourceText:"Please review the attached extension."},investments:[],entities:[]});
  assert.match(prompt,/requested signatures, executed amendments/);
  assert.match(prompt,/never infer that an attachment was signed/);
  assert.match(prompt,/if source text is unavailable, report unresolved/);
});
test("coverage reports counts, never filenames, source quotes or warning contents",()=>{
  const result=describeSkippedAnalysisCoverage({documents:[{name:"PRIVATE.pdf",extractionStatus:"parsed"},{name:"secret.docx",extractionStatus:"not-parsed"}],children:[{audit:{counts:{extractedFacts:2,materialDevelopments:1,proposedChanges:0,warnings:3},warnings:["secret"]}}]});
  assert.match(result,/documents 2/);
  assert.match(result,/parsed 1/);
  assert.match(result,/not parsed or unresolved 1/);
  assert.match(result,/facts 2/);
  assert.match(result,/developments 1/);
  assert.doesNotMatch(result,/PRIVATE|secret/);
});
