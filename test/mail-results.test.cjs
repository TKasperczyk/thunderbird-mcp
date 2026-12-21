"use strict";

const { it } = require("node:test");
const assert = require("node:assert/strict");
const { loadPrivacyRuntime } = require("./helpers/privacy-access.cjs");

it("provides search metadata without breaking unpaged text readers", async () => {
  const r = loadPrivacyRuntime();
  const tools = (await r.http("tools/list")).result.tools;
  const search = tools.find(t => t.name === "searchMessages");
  assert.equal(search.annotations.readOnlyHint, true);
  assert.equal(search.outputSchema.type, "object");
  assert.equal(tools.find(t => t.name === "deleteMessages").annotations.destructiveHint, true);
  r.handlerResults.set("searchMessages", { messages: [{ id: "mid", folderPath: "path" }], offset: 0, limit: 1, hasMore: true });
  const result = (await r.http("tools/call", { name: "searchMessages", arguments: { query: "" } })).result;
  assert.ok(Array.isArray(JSON.parse(result.content[0].text)));
  assert.equal(result.structuredContent.nextOffset, 1);
  assert.equal(result.structuredContent.messages[0].messageId, "mid");
  assert.equal(result.structuredContent.truncated, false);
});

it("marks domain errors as failed tool calls", async () => {
  const r = loadPrivacyRuntime();
  r.handlerResults.set("searchMessages", { error: "No index" });
  const result = (await r.http("tools/call", { name: "searchMessages", arguments: { query: "x" } })).result;
  assert.equal(result.isError, true);
  assert.equal(result.structuredContent.error, "No index");
});
