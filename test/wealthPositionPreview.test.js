const test = require("node:test");
const assert = require("node:assert/strict");
const {previewPositions} = require("../services/wealthPositionPreview");
const bindings = [{accountId:"A",entityId:"one"},{accountId:"B",entityId:"two"}];
const stock = Object.freeze({accountId:"A",securityId:"common",quantity:5,notes:"private"});
test("same security in different accounts remains distinct; exclude private fields",()=>{
  const result=previewPositions([stock,{...stock,accountId:"B"}],bindings);
  assert.deepEqual(result.preview.map(r=>r.entityId),["one","two"]);
  assert.deepEqual(Object.keys(result.preview[0]),["index","entityId","securityId","quantity"]);
});
test("hold both duplicates without suppressing a separate warrant",()=>{
  const result=previewPositions([stock,stock,{...stock,securityId:"warrant"}],bindings);
  assert.deepEqual(result.held.map(r=>r.index),[0,1]);
  assert.deepEqual(result.preview.map(r=>r.securityId),["warrant"]);
});
test("reject conflicting bindings and hold unknown or conflicting owner",()=>{
  assert.throws(()=>previewPositions([stock],[...bindings,{accountId:"A",entityId:"two"}]));
  const result=previewPositions([{...stock,accountId:"a"},{...stock,entityId:"two"}],bindings);
  assert.deepEqual(result.held.map(r=>r.reason),["unmapped account","ownership conflict"]);
});
test("ticker alone and missing quantity cannot qualify",()=>{
  for(const row of [{...stock,securityId:"",ticker:"XYZ"},{...stock,quantity:null}])
    assert.equal(previewPositions([row],bindings).held[0].reason,"invalid position");
});
