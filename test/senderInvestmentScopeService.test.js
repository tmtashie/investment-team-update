"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const { parseSenderInvestmentScopes, parseSharedAdvisorSenders, matchPolicyHolding } = require("../services/senderInvestmentScopeService");

const a = { id: "int-001", company: "North Star" };
const sibling = { id: "int-001-longer", company: "North Star Growth" };
const unrelated = { id: "else", company: "Unrelated Business" };

test("scope config accepts exact holding IDs and rejects legacy labels and normalized duplicate sender rules", () => {
  const rules = parseSenderInvestmentScopes('{" ADVISOR@example.test ":["int-001"]}');
  assert.deepEqual([...rules.get("advisor@example.test")], ["int-001"]);
  assert.throws(() => parseSenderInvestmentScopes("{bad"), /JSON/);
  assert.throws(() => parseSenderInvestmentScopes('{"advisor@example.test":["North Star"]}'), /exact saved holding IDs/);
  assert.throws(() => parseSenderInvestmentScopes('{"advisor@example.test":"int-001"}'), /exact saved holding IDs/);
  assert.throws(() => parseSenderInvestmentScopes('{"advisor@example.test":["int-001"]," ADVISOR@example.test ":["other"]}'), /unique exact email/);
  assert.deepEqual([...parseSharedAdvisorSenders(" ADVISOR@example.test,advisor@example.test ")], ["advisor@example.test"]);
  assert.throws(() => parseSharedAdvisorSenders("example.test"), /exact email/);
});

test("permission is exact ID membership and never overrides explicit or competing evidence", () => {
  const allowedIds = new Set([a.id]);
  const match = (sourceText, investments, restrictedInvestments = []) =>
    matchPolicyHolding({source:{sourceText}, investments, restrictedInvestments, allowedIds});
  assert.equal(match("North Star operating update", [a, unrelated]), a);
  assert.equal(match("North Star Growth operating update", [sibling]), null);
  assert.equal(match("North Star operating update", [{id:"int-001-longer",company:"North Star"}]), null);
  assert.equal(match("North Star and Unrelated Business", [a], [unrelated]), null);
  assert.equal(match("North Star operating update", [a], [{id:"int-002",company:"North Star"}]), null);
  assert.equal(match("North Star operating update", [], [a]), null);
});

test("shared advisors cannot be identified by contact metadata, URLs or a filename", () => {
  const investments = [a, unrelated];
  assert.equal(matchPolicyHolding({source:{sender:"advisor@northstar.test",filename:"North Star.pdf",sourceText:"Visit https://northstar.test or advisor@northstar.test."},investments}),null);
  assert.equal(matchPolicyHolding({source:{subject:"Unrelated Business report",sourceText:"Quarterly results"},investments}),unrelated);
});

test("a restricted sender can select one of two same-issuer entities only from an explicit investor-of-record field", () => {
  const investments = [
    { id:"w-bv",company:"Example Water",entity:"Beaman Ventures" },
    { id:"w-lee",company:"Example Water",entity:"Lee Beaman" }
  ];
  const allowedIds = new Set(investments.map(row=>row.id));
  const route = (text, parts=[text], options={}) => matchPolicyHolding({
    source:{sourceText:text},investments,allowedIds,directEvidence:parts,...options
  });
  const bv = "Example Water operating update\nInvestor entity: Beaman Ventures";
  const lee = "Example Water operating update\nInvestor of record: Lee Beaman";
  assert.equal(route(bv),investments[0]);
  assert.equal(route(lee),investments[1]);
  assert.equal(route(lee,[lee],{allowedIds:new Set(["w-bv"])}),null);
  assert.equal(route(lee,[lee],{allowedIds:undefined}),null);
  assert.equal(route(lee,[]),null);
  assert.equal(route("Example Water operating update for Lee Beaman"),null);
  assert.equal(route("Example Water operating update\nTo: Lee Beaman"),null);
  assert.equal(route("Example Water operating update\nInvestor: Lee Beaman or Beaman Ventures"),null);
  assert.equal(route("Example Water operating update\nInvestor: Lee Beaman\nLimited Partner: Unrecognized LP"),null);
  assert.equal(route("Example Water operating update\nInvestor: Lee Beaman\nInvestor: Beaman Ventures"),null);
  assert.equal(route(lee,["Example Water operating update","Investor: Lee Beaman"]),null);
  assert.equal(route(lee,[lee,"Investor: Beaman Ventures"]),null);
  assert.equal(route(lee,[lee],{investments:[investments[1]],restrictedInvestments:[investments[0]]}),null);
  const duplicate = {...investments[1],id:"w-lee-2"};
  assert.equal(route(lee,[lee],{investments:[...investments,duplicate]}),null);
  const other = { id:"b",company:"Separate Issuer",entity:"Lee Beaman" };
  assert.equal(route(lee+"\nSeparate Issuer performance was included.",[lee],
    {investments:[...investments,other]}),null);
});
