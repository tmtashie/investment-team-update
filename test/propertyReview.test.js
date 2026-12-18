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
