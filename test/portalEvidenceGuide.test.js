const test=require("node:test"),assert=require("node:assert/strict");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const guide=require("node:vm").runInNewContext(app.slice(app.indexOf("function portalEvidenceGuide("),app.indexOf("async function inspectSkippedSourceClick"))+";portalEvidenceGuide");
test("forwarded portal notices distinguish fund and partner records without echoing links",()=>{
  const lines=guide({originalBody:{text:"Financial statements, limited partner report and capital account statement available on ViewPoint https://example.org/private"}});
  assert.match(lines.join(" "),/ViewPoint.*Fund financial statements.*Partner capital statement.*Limited partner report/);
  assert.doesNotMatch(lines.join(" "),/example.org|https/);
});
test("funding and unrelated mail excluded; attachment presence is not proof",()=>{
  const notice={subject:"Quarterly reports",body:{text:"Intralinks portal"},attachments:[{}]};
  assert.match(guide(notice).join(" "),/Intralinks.*Check attachments/);
  assert.equal(guide({...notice,attention:{kind:"funding-action"}}).length,0);
  assert.equal(guide({subject:"Investor portal password reset"}).length,0);
});
