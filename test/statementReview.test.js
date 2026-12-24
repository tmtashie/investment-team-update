const test=require("node:test"),assert=require("node:assert/strict");
const {statementReview}=require("../services/statementReview");
const fileData=Buffer.from("%PDF-example").toString("base64");
const extract=async()=>({pages:[{pageNumber:2,text:"Investor Name\nQ3 2026\nNAV $5\nCapital returned $10\nNet loss $20\nunrelated secret"}],pageCount:2});
test("bounded evidence, original page, no full text or accounting entries",async()=>{
  const data=await statementReview({fileData},extract);
  assert.equal(data.limited,true);
  assert.equal(data.sections.length,6);
  for(const section of data.sections.slice(0,5))assert.equal(section.items[0].page,2);
  assert.ok(!JSON.stringify(data).includes("unrelated secret"));
  assert.equal(data.digest,(await statementReview({fileData},extract)).digest);
  assert.deepEqual(Object.keys(data),["digest","sections","limited"]);
});
test("no URLs, malformed uploads, oversized data or unexpected parameters",async()=>{
  for(const bad of [null,{}, {fileData,url:"https://example.org"},{fileData:"http:"},{fileData:"AAAA"},{fileData:"a".repeat(6990509)}])
    await assert.rejects(statementReview(bad,extract),/Invalid/);
});
test("missing and capped text do not become zero balances",async()=>{
  await assert.rejects(statementReview({fileData},async()=>({pages:[]})),/No readable/);
  const data=await statementReview({fileData},async()=>({pages:[{pageNumber:1,text:"NAV\n".repeat(10)}]}));
  assert.equal(data.sections[2].items.length,6);
  assert.equal(data.limited,true);
  assert.equal(data.sections[4].items.length,0);
});
test("route enforces current individual access and never calls proposal analysis",async()=>{
  const fs=require("node:fs"),path=require("node:path");
  const server=fs.readFileSync(path.join(__dirname,"../server.js"),"utf8");
  const src=server.slice(server.indexOf('  if(request.method==="POST" && url.pathname==="/api/bv-intelligence/statement-review"'),server.indexOf('  if (request.method==="POST" && url.pathname==="/api/bv-intelligence/historical-inspect"'));
  const request={method:"POST",headers:{"content-type":"application/json"}};
  for(const [user,role,expected] of [[null,null,401],[{email:"a",role:"editor"},"master-editor",403],[{email:"a",role:"master-editor"},"editor",403],[{email:"a",role:"master-editor"},"master-editor",200]]){
    let code,reads=0;
    await require("node:vm").runInNewContext("(async()=>{"+src+"})()",{
      request,response:{},url:{pathname:"/api/bv-intelligence/statement-review"},TEAM_USERS:{a:{role}},getSessionUser:()=>user,
      parseRequestBody:async()=>{reads++;return {fileData}},extractPdfTextFromUpload:extract,
      require:name=>{assert.equal(name,"./services/statementReview");return {statementReview}},
      sendJson:(_,status,data,headers)=>{code=status;assert.match(headers["Cache-Control"],/no-store/)}
    });
    assert.equal(code,expected);assert.equal(reads,expected===200?1:0);
  }
});
test("flattened PDF pages retain distant matches and flag omitted context",async()=>{
  const text="NAV $1 "+"x ".repeat(270)+"NAV $2";
  const data=await statementReview({fileData},async()=>({pages:[{pageNumber:1,text}]}));
  assert.equal(data.limited,true);
  assert.match(data.sections[2].items[1].text,/NAV \$2/);
});
test("real extraction service handles a synthetic statement PDF",async()=>{
  const {extractPdfTextFromUpload}=require("../services/pdfTextExtractionService");
  const stream="BT /F1 12 Tf 36 700 Td (Investor Example Q3 2026 NAV 1200) Tj ET";
  const objects=["<< /Type /Catalog /Pages 2 0 R >>","<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>","<< /Length "+stream.length+" >>\nstream\n"+stream+"\nendstream"];
  let pdf="%PDF-1.4\n",xref="xref\n0 6\n0000000000 65535 f \n";
  objects.forEach((obj,i)=>{xref+=String(pdf.length).padStart(10,"0")+" 00000 n \n";pdf+=(i+1)+" 0 obj\n"+obj+"\nendobj\n";});
  pdf+=xref+"trailer\n<< /Root 1 0 R /Size 6 >>\nstartxref\n"+pdf.length+"\n%%EOF\n";
  const data=await statementReview({fileData:Buffer.from(pdf).toString("base64")},extractPdfTextFromUpload);
  assert.match(data.sections[2].items[0].text,/NAV 1200/);
});

test("explicit flattened partner-capital header gives bounded type and owner-name cues without assigning an account",async()=>{
 const text="Example Manager Partners’ Capital Statement Name of Fund Example Fund I, L.P. Period Ended March 31, 2026 Investor Lee A. Beaman Change in partner’s capital Quarter-to-Date Year-to-Date Inception-to-Date";
 for(const sample of [text,text.replace("Statement Name", "Statement\nName").replace("Investor Lee", "Investor\nLee")]){
  const data=await statementReview({fileData},async()=>({pages:[{pageNumber:1,text:sample}],pageCount:1}));
  assert.deepEqual(data.scope,{types:["Partner account"],owners:["Lee Beaman"],pages:[1]});
  assert.equal(data.reportHeading,undefined);
  assert.ok(!Object.hasOwn(data,"account")&&!Object.hasOwn(data,"ownerConfirmed"));
 }
 const {statementScope}=require("../services/statementReview");
 const scope=(text,pageNumber=1)=>statementScope({pages:[{pageNumber,text}]});
 assert.deepEqual(scope(text.replace("Lee A. Beaman","Beaman Ventures LP")).owners,["Beaman Ventures"]);
 for(const bad of [text.replace("Lee A. Beaman","Lee A. Beaman Family Trust"),text.replace("Name of Fund","Mention of Fund"),text.replace("L.P.","Family"),text.replace("Period Ended","Draft Period"),text.replace("Change in partner’s capital","For reference"),text+" Investor Another Person",text+" "+text]){
  assert.deepEqual(scope(bad).owners,[]);
 }
 assert.deepEqual(scope(text,2).owners,[]);
 assert.deepEqual(scope("Financial Statements Example Fund I, L.P. March 31, 2026 notes about Investor Lee A. Beaman").owners,[]);
 assert.deepEqual(scope(text+" Investor Name: Beaman Ventures").owners,["Beaman Ventures"]); // explicit existing owner-label cue, conflicting header held
});

test("synthetic administrator-style PDF exercises the real extractor and partner heading cue",async()=>{
 const {extractPdfTextFromUpload}=require("../services/pdfTextExtractionService");
 const lines=["Example Manager","Partners' Capital Statement","Name of Fund","Example Fund I, L.P.","Period Ended","June 30, 2026","Investor","Lee A. Beaman","Change in partner's capital","Quarter-to-Date"];
 const stream="BT /F1 12 Tf 36 700 Td "+lines.map((line,i)=>(i?"0 -18 Td ":"")+"("+line+") Tj").join(" ")+" ET";
 const objects=["<< /Type /Catalog /Pages 2 0 R >>","<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
 "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
 "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>","<< /Length "+stream.length+" >>\nstream\n"+stream+"\nendstream"];
 let pdf="%PDF-1.4\n",xref="xref\n0 6\n0000000000 65535 f \n";
 objects.forEach((obj,i)=>{xref+=String(pdf.length).padStart(10,"0")+" 00000 n \n";pdf+=(i+1)+" 0 obj\n"+obj+"\nendobj\n";});
 pdf+=xref+"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n"+(pdf.length)+"\n%%EOF\n";
 const r=await statementReview({fileData:Buffer.from(pdf).toString("base64")},extractPdfTextFromUpload);
 assert.deepEqual(r.scope,{types:["Partner account"],owners:["Lee Beaman"],pages:[1]});
 assert.equal(r.reportHeading,undefined);
});
