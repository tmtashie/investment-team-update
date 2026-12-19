const test = require("node:test");
const assert = require("node:assert/strict");
const { createAiEmailIntakeService } = require("../services/aiEmailIntakeService");
const user = {role:"master-editor",email:"editor@example.test"};
const request = {user,graphMessageId:"graph-1"};
function fixture({entryOverrides = {}, messageOverrides = {}, allowedSenders = "sender@example.test", prior = false, change = false} = {}) {
  const entry = {graphMessageId:"graph-1", internetMessageId:"internet-1", sender:"sender@example.test",
    status:"skipped", proposalIds:[], processedAt:"2026-12-15", analysisAudits:[{warnings:["Prior warning"],skipReason:"No actionable evidence"}], ...entryOverrides};
  const message = {id:"graph-1", internetMessageId:"internet-1", sender:"sender@example.test", subject:"Example",
    body:"Current text\nFrom: quoted history", pdfAttachments:[{id:"p",name:"report.pdf",contentBytes:"AA==",isPdf:true}],
    attachments:[{id:"p",name:"report.pdf",isPdf:true},{id:"x",name:"sheet.xlsx",isPdf:false}],
    unresolvedAttachments:[{name:"missing.pdf"}], ...messageOverrides};
  let calls = 0, reads = 0;
  const service = createAiEmailIntakeService({
    allowedSenders, hasAnySourceProposal:()=>prior,
    stateService:{findByMessage:()=>{reads++; return change && reads>1 ? {...entry,status:"processed"} : entry;},
      upsertEntry:()=>assert.fail("must not write intake state")},
    graphMailService:{isConfigured:()=>true,fetchIntakeMessageById:async(id,options)=>{
      calls++; assert.equal(id,"graph-1"); assert.equal(options.expectedInternetMessageId,entry.internetMessageId);
      assert.ok(options.selectMessage({sender:"sender@example.test"}));
      assert.equal(options.selectMessage({sender:"other@example.test"}),false);
      return message;
    }},
    extractPdfTextFromUpload:async()=>({combinedText:"x".repeat(15000)}),
    saveUpload:()=>assert.fail("must not write attachments"),
    analyzeInvestmentUpdate:()=>assert.fail("must not call AI"),
    analyzePotentialNewDeal:()=>assert.fail("must not call AI"),
    analyzePotentialNewDeals:()=>assert.fail("must not call AI"),
    saveAiUpdateProposal:()=>assert.fail("must not create proposals")
  });
  return {service, calls:()=>calls, entry};
}
test("inspection returns bounded current text, extraction and stored audit without writes",async()=>{
  const f=fixture(), before=JSON.stringify(f.entry);
  const result=await f.service.inspectSkippedSource(request);
  assert.equal(result.body.text,"Current text");
  assert.equal(result.attachments[0].characters,15000);
  assert.equal(result.attachments[0].text.length,12000);
  assert.equal(result.attachments[0].truncated,true);
  assert.deepEqual(result.attachments.slice(1).map(x=>x.status),["Not parsed","Spreadsheet — read-only owner-specific review required"]);
  assert.equal(result.recoveryPreview.status,"blocked");
  assert.equal(result.attention.kind,"inspection-hold");
  assert.equal(result.attachments[2].name,"sheet.xlsx");
  assert.equal("text" in result.attachments[2],false);
  assert.deepEqual(result.audits[0].warnings,["Prior warning"]);
  assert.equal(JSON.stringify(f.entry),before);
  assert.equal(f.calls(),1);
  assert.equal("contentBytes" in result.attachments[0],false);
});
test("inspection rejects unauthorized roles and invalid source IDs before any Graph access", async()=>{
  const f=fixture();
  await assert.rejects(f.service.inspectSkippedSource({...request,user:{role:"editor"}}),{statusCode:403});
  await assert.rejects(f.service.inspectSkippedSource({...request,graphMessageId:""}),{statusCode:400});
  assert.equal(f.calls(),0);
});
test("inspection blocks absent or ineligible state, prior proposals, or an unconfigured allowlist",async()=>{
  for (const options of [
    {entryOverrides:{status:"processed"}},{entryOverrides:{sender:"other@example.test"}},
    {entryOverrides:{internetMessageId:""}},{entryOverrides:{proposalIds:["prior"]}},
    {entryOverrides:{graphMessageId:"other"}},{prior:true},{allowedSenders:""}
  ]) {
    const f=fixture(options);
    await assert.rejects(f.service.inspectSkippedSource(request),error=>[403,409].includes(error.statusCode));
    assert.equal(f.calls(),0);
  }
});
test("inspection fails closed on source identity mismatch or changed state",async()=>{
  for (const options of [
    {messageOverrides:{internetMessageId:"other"}},
    {messageOverrides:{id:"other"}},
    {messageOverrides:{sender:"other@example.test"}},
    {change:true}
  ]) {
    const f=fixture(options);
    await assert.rejects(f.service.inspectSkippedSource(request),{statusCode:409});
  }
});
