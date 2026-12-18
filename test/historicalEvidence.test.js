const test=require("node:test"),assert=require("node:assert/strict");
const {historicalEvidence}=require("../services/statementReview");
const attachment={id:"first",name:"report.pdf",contentBytes:"private binary"};
const message={pdfAttachments:[attachment]};
const pdf={pages:[{pageNumber:4,text:"Net income 120\nNAV 300\nDistribution 25"}]};
test("identify source page and topic without returning file contents or assuming reporting identity",()=>{
  const result=historicalEvidence(pdf,message,attachment);
  assert.deepEqual(result.sections.map(s=>s.label),["Balances","Capital flows","Operations"]);
  assert.ok(result.sections.every(s=>s.items[0].page===4));
  assert.doesNotMatch(JSON.stringify(result),/private binary|contentBytes|digest/);
});
test("exclude missing identifiers, ambiguous attachments, blank pages and failed extraction",()=>{
  for(const source of [undefined,{error:"bad"}, {pages:[]}])assert.equal(historicalEvidence(source,message,attachment),null);
  assert.equal(historicalEvidence(pdf,{pdfAttachments:[attachment,attachment]},attachment),null);
  assert.equal(historicalEvidence(pdf,message,{...attachment,id:null}),null);
});
test("do not discard partner rows or silently reconcile conflicting totals",()=>{
  const text="Distributions     Equity\nExample LP $ 10,000           $ 3,200\nTOTAL $ 20,000       $ 3,200";
  const result=historicalEvidence({pages:[{pageNumber:2,text}]},message,attachment);
  const rows=result.sections.at(-1).items;
  assert.deepEqual(rows.map(i=>i.text),["Example LP $ 10,000 $ 3,200","TOTAL $ 20,000 $ 3,200"]);
});
