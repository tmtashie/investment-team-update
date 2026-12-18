const test=require("node:test"),assert=require("node:assert/strict");
const {propertyReview}=require("../services/propertyReview");
const sender="mickey.parks@parkingmgt.com";
test("never route a mixed property statement as one parcel",()=>{
  for(const suffix of [" and 1521 McGavock St"," / 200 Example"," & other assets"])
    assert.equal(propertyReview(sender,"1500 Demonbreun St"+suffix),"hold-mixed");
  assert.equal(propertyReview(sender,"1500 Demonbreun Street"),"inspect-only");
  assert.equal(propertyReview(sender,"1521 McGavock"),null);
  assert.equal(propertyReview(sender+".example","1500 Demonbreun"),null);
});
test("hold statement notices without treating ordinary communications as portal reports",()=>{
  const {inspectionHold}=require("../services/propertyReview");
  for(const subject of ["Q3 2026 Capital Statement","Quarterly Reports 09/30/2026","Financial Statements, LP Report"]){
    assert.match(inspectionHold({subject}),/underlying/);
    assert.equal(inspectionHold({subject,hasAttachments:true}),"");
  }
  assert.match(inspectionHold({subject:"1500 Demonbreun and 1521 McGavock",sender,hasAttachments:true}),/Multiple/);
  assert.equal(inspectionHold({subject:"Operating update"}),"");
});
