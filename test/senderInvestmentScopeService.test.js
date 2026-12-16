"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { parseSenderInvestmentScopes, scopeInvestmentsForSender } = require("../services/senderInvestmentScopeService");

test("parses and normalizes explicit sender scopes", () => {
  const rules = parseSenderInvestmentScopes(JSON.stringify({ " Advisor@Example.com ": ["Alpha Theory", "Alpha Theory", "On3"] }));
  assert.deepEqual(rules.get("advisor@example.com"), ["alpha theory", "on3"]);
});

test("filters a configured sender to named investments only", () => {
  const rules = parseSenderInvestmentScopes('{"advisor@example.com":["Anthropic"]}');
  const investments = [{ id: "a", company: "Anthropic" }, { id: "b", company: "Unrelated Opportunity" }];
  const result = scopeInvestmentsForSender({ sender: "ADVISOR@example.com", investments, rules });
  assert.equal(result.configured, true);
  assert.deepEqual(result.investments.map(row => row.id), ["a"]);
});

test("leaves unconfigured senders unchanged", () => {
  const investments = [{ id: "a", company: "Anthropic" }];
  const result = scopeInvestmentsForSender({ sender: "other@example.com", investments, rules: new Map() });
  assert.equal(result.configured, false);
  assert.equal(result.investments, investments);
});

test("fails closed for malformed scope configuration", () => {
  assert.throws(() => parseSenderInvestmentScopes("{bad"), /valid JSON/);
  assert.throws(() => parseSenderInvestmentScopes('{"bad-address":[]}'), /valid email/);
});
