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
