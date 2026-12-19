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
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([["Investor name","Account"],["Other Investor",987654],["Beaman Ventures LP",3000]]),sheet);
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([["Beaman Ventures LP",1000]]),"Hidden Sheet");
  XLSX.utils.book_set_sheet_visibility(wb,1,1);
  const bytes=XLSX.write(wb,{type:"buffer",bookType:"xlsx",compression:true});
  const fileData=bytes.toString("base64");
  // Direct synthetic-only preflight and parse preserve diagnostic stack locations if integration fails.
  assert.equal(validatePackage(bytes),true);
  assert.equal(reviewWorkbook({fileData}).status,"selection-required");
  assert.equal(reviewWorkbook({fileData,...scope}).status,"exact-owner-cue");
  const inv=await reviewWorkbookIsolated({fileData});
  assert.equal(inv.status,"selection-required");assert.deepEqual(inv.visibleSheets,[sheet]);
  const result=await reviewWorkbookIsolated({fileData,...scope});
  assert.equal(result.status,"exact-owner-cue");assert.deepEqual(result.matchCells,["A3"]);
  assert.doesNotMatch(JSON.stringify(result),/Other Investor|987654|3000|Hidden Sheet/);
});
