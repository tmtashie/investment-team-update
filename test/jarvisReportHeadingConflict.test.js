const test=require("node:test");
const assert=require("node:assert/strict");
const {quarterlyReportHeading}=require("../services/reportHeadingReview");
const pdf=third=>({pageCount:3,pages:[{pageNumber:1,text:"Cedar Fund II L.P. Quarterly Report Q3 2026"},{pageNumber:2,text:"Cedar Fund II L.P. Status of the Portfolio for the period ended 9/30/2026"},{pageNumber:3,text:third}]});
test("conflicting legal vehicle defeats corroboration even on same period",()=>assert.equal(quarterlyReportHeading(pdf("Cedar Fund III L.P. Quarterly Report for the period ended 9/30/2026")),null));
test("matching legal vehicle remains corroborated",()=>assert.equal(quarterlyReportHeading(pdf("Cedar Fund II L.P. Quarterly Report for the period ended 9/30/2026")).vehicle,"Cedar Fund II L.P."));
test("incidental portfolio holding mention does not defeat corroboration",()=>assert.ok(quarterlyReportHeading(pdf("Portfolio holdings include Cedar Fund III L.P. Quarterly Report"))));
