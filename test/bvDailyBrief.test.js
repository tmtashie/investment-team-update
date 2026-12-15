const test = require("node:test");
const assert = require("node:assert/strict");
const { buildBvDailyBrief } = require("../public/aiUpdateSafety");

test("daily brief separates new pending, backlog and today's review decisions at Central midnight", () => {
  const now = new Date("2026-12-15T20:30:00Z");
  const rows = [
    {id:"new",status:"pending",createdAt:"2026-12-15T06:00:00Z",sourceDate:"2026-11-07"},
    {id:"old",status:"pending",createdAt:"2026-12-15T05:59:59Z"},
    {id:"unknown",status:"pending",createdAt:"invalid"},
    {id:"approved-today",status:"approved",createdAt:"2026-09-01",reviewedAt:"2026-12-15T18:30:00Z"},
    {id:"approved-yesterday",status:"approved",reviewedAt:"2026-12-15T05:59:59Z"},
    {id:"rejected-today",status:"rejected",reviewedAt:"2026-12-15T20:00:00Z"},
    {id:"rejected-earlier",status:"rejected",reviewedAt:"2026-12-13T20:00:00Z"},
    {id:"superseded",status:"superseded",reviewedAt:"2026-12-15T20:00:00Z"}
  ];
  const before=JSON.stringify(rows);
  const result=buildBvDailyBrief(rows,now);
  assert.equal(result.day,"2026-12-15");
  assert.deepEqual(result.newPending.map(x=>x.id),["new"]);
  assert.deepEqual(result.backlog.map(x=>x.id),["old","unknown"]);
  assert.deepEqual(result.approved.map(x=>x.id),["approved-today"]);
  assert.equal(result.dismissedCount,1);
  assert.equal(JSON.stringify(rows),before);
});
test("daily brief uses daylight-saving Central calendar date and does not turn missing dates into decisions",()=>{
  const rows=[{id:"approved-without-date",status:"approved"},{id:"pending",status:"pending",createdAt:"2026-07-15T05:00:00Z"}];
  const result=buildBvDailyBrief(rows,new Date("2026-07-15T05:00:01Z"));
  assert.equal(result.day,"2026-07-15");
  assert.deepEqual(result.newPending.map(x=>x.id),["pending"]);
  assert.deepEqual(result.approved,[]);
});
test("empty brief has no fabricated activity",()=>{
  const result=buildBvDailyBrief(null,new Date("2026-12-15T12:00:00Z"));
  assert.deepEqual(result.newPending,[]);
  assert.deepEqual(result.backlog,[]);
  assert.deepEqual(result.approved,[]);
  assert.equal(result.dismissedCount,0);
});
