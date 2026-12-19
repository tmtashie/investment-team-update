const test=require("node:test"),assert=require("node:assert/strict"),fs=require("node:fs"),path=require("node:path"),zlib=require("node:zlib");
const {validatePackage,reviewWorkbook,reviewWorkbookIsolated,scopeFromWorkbook,periodCue,crc32}=require("../services/workbookScopeReview");
const dir=path.join(__dirname,"..");
const sheet="Investor Summary - August 2026";
const scope={sheet,owner:"Beaman Ventures LP",period:"2026-08"};
const contentTypes='<Types><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>';
function zip(extra={},patch=(local,central,raw)=>{}){
  let offset=0;const locals=[],centrals=[];
  const entries={"[Content_Types].xml":contentTypes,"xl/workbook.xml":"<workbook/>","xl/_rels/workbook.xml.rels":"<Relationships/>",...extra};
  for(const [name,value] of Object.entries(entries)){
    const n=Buffer.from(name),raw=Buffer.from(value),compressed=zlib.deflateRawSync(raw),crc=crc32(raw);
    const local=Buffer.alloc(30);local.writeUInt32LE(0x04034b50);local.writeUInt16LE(20,4);local.writeUInt16LE(8,8);
    local.writeUInt32LE(crc,14);local.writeUInt32LE(compressed.length,18);local.writeUInt32LE(raw.length,22);local.writeUInt16LE(n.length,26);
    const central=Buffer.alloc(46);central.writeUInt32LE(0x02014b50);central.writeUInt16LE(20,4);central.writeUInt16LE(20,6);
    central.writeUInt16LE(8,10);central.writeUInt32LE(crc,16);central.writeUInt32LE(compressed.length,20);central.writeUInt32LE(raw.length,24);
    central.writeUInt16LE(n.length,28);central.writeUInt32LE(offset,42);
    patch(local,central,raw,name);
    locals.push(local,n,compressed);centrals.push(central,n);offset+=local.length+n.length+compressed.length;
  }
  const center=Buffer.concat(centrals),end=Buffer.alloc(22);end.writeUInt32LE(0x06054b50);end.writeUInt16LE(Object.keys(entries).length,8);end.writeUInt16LE(Object.keys(entries).length,10);end.writeUInt32LE(center.length,12);end.writeUInt32LE(offset,16);
  return Buffer.concat([...locals,center,end]);
}
function workbook(ws={}){
  return {SheetNames:[sheet,"Hidden Sheet"],Workbook:{Sheets:[{name:sheet,Hidden:0},{name:"Hidden Sheet",Hidden:1}]},
    Sheets:{[sheet]:{"!ref":"A1:D5",A1:{t:"s",v:"Another Investor"},B2:{t:"s",v:"Beaman Ventures LP"},C2:{t:"n",v:987654},...ws},"Hidden Sheet":{A1:{t:"s",v:"Beaman Ventures LP"}}}};
}
test("ZIP preflight rejects external, macro, ZIP traversal, forged metadata, bad expansion, and DTD before parser",()=>{
  assert.equal(validatePackage(zip()),true);
  const invalid=[
    zip({"xl/externalLinks/externalLink1.xml":"abc"}),zip({"xl/vbaProject.bin":"x"}),
    zip({"../unsafe.xml":"x"}),zip({"xl/../../bad.xml":"x"}),
    zip({"xl/sheet.xml":"<!DOCTYPE x [<!ENTITY a SYSTEM 'file:///secret'>]><x/>"}),
    zip({"xl/_rels/workbook.xml.rels":'<Relationship TargetMode="External"/>'}),
    zip({"xl/sheet.xml":"z".repeat(2*1024*1024+1)}),
    zip({},(l,c)=>{l.writeUInt16LE(1,6);c.writeUInt16LE(1,8);}),
    zip({},(l,c)=>{l.writeUInt32LE(1,22);c.writeUInt32LE(1,24);}),
    zip({},(l,c)=>{l.writeUInt32LE(0x12345678,14);c.writeUInt32LE(0x12345678,16);})
  ];
  for(const bytes of invalid){
    assert.throws(()=>reviewWorkbook({fileData:bytes.toString("base64")},()=>assert.fail("unsafe ZIP passed parser")));
  }
});
test("inventory shows visible names only; explicit sheet, owner and month return only exact visible owner coordinates",()=>{
  const base={fileData:zip().toString("base64")};
  const list=reviewWorkbook(base,()=>workbook());
  assert.deepEqual(list.visibleSheets,[sheet]);assert.equal(list.hiddenSheetCount,1);assert.equal(list.status,"selection-required");
  assert.match(list.digest,/^[0-9a-f]{64}$/);
  const actual=reviewWorkbook({...base,...scope},(_bytes,opts)=>{
    assert.equal(opts.sheets,sheet);assert.equal(opts.sheetRows,501);assert.equal(opts.bookVBA,false);
    return workbook();
  });
  assert.equal(actual.status,"exact-owner-cue");assert.deepEqual(actual.matchCells,["B2"]);
  const serialized=JSON.stringify(actual);
  assert.doesNotMatch(serialized,/Another Investor|987654|Hidden Sheet/);
  assert.throws(()=>reviewWorkbook({...base,...scope,owner:"Another Investor"},()=>assert.fail("unauthorized owner")));
  assert.throws(()=>scopeFromWorkbook(workbook(),{...scope,sheet:"Hidden Sheet"}));
});
test("month cue cannot be inferred from filename, partial rows, ambiguous values or cached formula cells",()=>{
  assert.equal(periodCue(sheet,"2026-08"),true);
  for(const name of ["April 2026", "August 2026 / September 2026","Investor 2026","Investor August 2025"])assert.equal(periodCue(name,"2026-08"),false);
  assert.equal(scopeFromWorkbook(workbook(),{...scope,period:"2026-09"}).status,"period-unconfirmed");
  assert.equal(scopeFromWorkbook(workbook({B2:{t:"s",v:"Beaman Ventures LP",f:'="Beaman Ventures LP"'}}),scope).status,"owner-unconfirmed");
  assert.equal(scopeFromWorkbook(workbook({C3:{t:"s",v:"Beaman Ventures LP"}}),scope).status,"ambiguous");
  assert.equal(scopeFromWorkbook(workbook({B2:{t:"s",v:"Beaman Ventues LP"}}),scope).status,"owner-unconfirmed");
  assert.equal(scopeFromWorkbook(workbook({"!rows":[{}, {hidden:true}]}),scope).status,"owner-unconfirmed");
  assert.equal(scopeFromWorkbook(workbook({"!cols":[{}, {hidden:true}]}),scope).status,"owner-unconfirmed");
  assert.equal(scopeFromWorkbook(workbook({"!fullref":"A1:D2000"}),scope).status,"partial");
});
test("authorized workbook route is separate and no-store; client verifies file and scope before displaying",()=>{
  const server=fs.readFileSync(path.join(dir,"server.js"),"utf8");
  const start=server.indexOf('url.pathname==="/api/bv-intelligence/workbook-scope-review"');
  const route=server.slice(start,server.indexOf('url.pathname==="/api/bv-intelligence/historical-inspect"',start));
  assert.match(route,/private, no-store/);assert.match(route,/TEAM_USERS\[user.email\]\?\.role!=="master-editor"/);
  assert.match(route,/parseRequestBody\(request,1400000\)/);assert.match(route,/reviewWorkbookIsolated/);
  assert.doesNotMatch(route,/saveUpload|saveAiUpdateProposal|sendEmail|analyzeInvestmentUpdate/);
  const app=fs.readFileSync(path.join(dir,"public/app.js"),"utf8");
  const ui=app.slice(app.indexOf("function workbookScopeReviewPanel("),app.indexOf("function statementReviewPanel("));
  assert.match(ui,/data.digest!==digest/);assert.match(ui,/data.owner!==selectedScope.owner/);assert.match(ui,/isMasterEditor\(\)/);
  assert.doesNotMatch(ui,/innerHTML|stageHistorical|sendEmail/);
});
let XLSX;try{XLSX=require("xlsx");}catch{}
test("genuine synthetic XLSX is inspected in isolated worker, with no third-party rows or values", {skip:!XLSX},async()=>{
  // Independent openpyxl-generated synthetic XLSX: normal OOXML, one visible
  // exact owner, duplicated hidden owner labels, separate hidden worksheet.
  // The SheetJS writer's package does not meet our narrow ZIP profile;
  // exercise the actual parser on a validated ordinary XLSX instead.
  const fileData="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";
  const bytes=Buffer.from(fileData,"base64");
  // Direct synthetic-only preflight and parse preserve diagnostic stack locations if integration fails.
  assert.equal(validatePackage(bytes),true);
  assert.equal(reviewWorkbook({fileData}).status,"selection-required");
  assert.equal(reviewWorkbook({fileData,...scope}).status,"exact-owner-cue");
  const inv=await reviewWorkbookIsolated({fileData});
  assert.equal(inv.status,"selection-required");assert.deepEqual(inv.visibleSheets,[sheet]);
  const result=await reviewWorkbookIsolated({fileData,...scope});
  assert.equal(result.status,"exact-owner-cue");assert.deepEqual(result.matchCells,["A3"]);assert.equal(result.hiddenRowsOrColumns,true);
  assert.doesNotMatch(JSON.stringify(result),/Other Investor|987654|3000|Hidden Sheet/);
});
