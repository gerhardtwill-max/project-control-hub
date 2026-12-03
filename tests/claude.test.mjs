import { test } from "node:test";
import assert from "node:assert/strict";
import { callTool } from "../src/js/claude.js";
import * as ai from "../src/js/claude.js";

const tool = { name: "record_x", description: "Record x.", input_schema: { type: "object", properties: { a: { type: "string" }, nested: { type: "object", properties: { b: { type: "integer" } } } }, required: ["a"] } };

function fakeFetch(handler) {
  const calls = [];
  const f = async (url, init) => {
    const body = JSON.parse(init.body);
    body.__headers = init.headers;
    calls.push(body);
    const { status = 200, json } = handler(body, calls.length);
    return { ok: status < 300, status, json: async () => json };
  };
  f.calls = calls;
  return f;
}
const ok = (content, stop = "end_turn") => ({ json: { content, stop_reason: stop } });
const refuse = (msg) => ({ status: 400, json: { type: "error", error: { type: "invalid_request_error", message: msg } } });

test("Sonnet 5.5: structured outputs first, schema made strict, JSON read from text", async () => {
  const f = fakeFetch((b) => {
    assert.equal(b.output_config.format.type, "json_schema");
    assert.equal(b.output_config.format.schema.additionalProperties, false);
    assert.equal(b.output_config.format.schema.properties.nested.additionalProperties, false);
    assert.equal(b.tools, undefined);
    return ok([{ type: "text", text: '{"a":"yes","nested":{"b":2}}' }]);
  });
  const out = await callTool({ apiKey: "k", model: "claude-sonnet-5-5", system: "s", userContent: "u", tool, fetchImpl: f });
  assert.deepEqual(out, { a: "yes", nested: { b: 2 } });
  assert.equal(f.calls.length, 1);
});

test("Haiku 5.5: forced tool call first", async () => {
  const f = fakeFetch((b) => { assert.equal(b.tool_choice.type, "tool"); return ok([{ type: "tool_use", name: "record_x", input: { a: "h" } }], "tool_use"); });
  assert.deepEqual(await callTool({ apiKey: "k", model: "claude-haiku-5-5", system: "s", userContent: "u", tool, fetchImpl: f }), { a: "h" });
});

test("Falls back when structured outputs are refused, and remembers the method", async () => {
  const model = "claude-opus-5-5";
  const f = fakeFetch((b) => {
    if (b.output_config) return refuse("output_config.format: not supported");
    if (b.tool_choice?.type === "tool") return refuse('tool_choice: type "tool" and "any" are not supported for this model.');
    return ok([{ type: "text", text: "Calling the tool." }, { type: "tool_use", name: "record_x", input: { a: "auto" } }], "tool_use");
  });
  assert.deepEqual(await callTool({ apiKey: "k", model, system: "s", userContent: "u", tool, fetchImpl: f }), { a: "auto" });
  assert.equal(f.calls.length, 3);
  await callTool({ apiKey: "k", model, system: "s", userContent: "u", tool, fetchImpl: f });
  assert.equal(f.calls.length, 4, "second call goes straight to the method that worked");
});

test("JSON inside a code fence is accepted", async () => {
  const f = fakeFetch(() => ok([{ type: "text", text: "```json\n{\"a\":\"fenced\"}\n```" }]));
  assert.deepEqual(await callTool({ apiKey: "k", model: "claude-sonnet-5-5-x", system: "s", userContent: "u", tool, fetchImpl: f }), { a: "fenced" });
});

test("A cut-off answer gives a clear message", async () => {
  const f = fakeFetch(() => ok([{ type: "text", text: '{"a":"' }], "max_tokens"));
  await assert.rejects(callTool({ apiKey: "k", model: "claude-sonnet-5-5-y", system: "s", userContent: "u", tool, fetchImpl: f }), /cut off/);
});

test("An unreadable answer reports what came back", async () => {
  const f = fakeFetch(() => ok([{ type: "text", text: "I could not find a contract in this text." }]));
  await assert.rejects(callTool({ apiKey: "k", model: "claude-sonnet-5-5-z", system: "s", userContent: "u", tool, fetchImpl: f }), /began: "I could not find/);
});

test("Key rejected", async () => {
  const f = fakeFetch(() => ({ status: 401, json: { error: { message: "invalid x-api-key" } } }));
  await assert.rejects(callTool({ apiKey: "k", model: "claude-sonnet-5-5-q", system: "s", userContent: "u", tool, fetchImpl: f }), /key was rejected/);
});

test("A safety refusal is marked as declined, with the model named", async () => {
  const f = fakeFetch(() => ok([], "refusal"));
  await assert.rejects(callTool({ apiKey: "k", model: "claude-sonnet-5-5-r", system: "s", userContent: "u", tool, fetchImpl: f }), (e) => e.declined === true && /claude-sonnet-5-5-r/.test(e.message));
});

test("Sonnet requests carry the refusal fallback; Haiku requests do not", async () => {
  const f = fakeFetch(() => ok([{ type: "text", text: '{"a":"x"}' }]));
  await callTool({ apiKey: "k", model: "claude-sonnet-5-5-fb", system: "s", userContent: "u", tool, fetchImpl: f });
  assert.equal(f.calls[0].fallbacks, "default");
  assert.equal(f.calls[0].__headers["anthropic-beta"], "server-side-fallback-2026-07-01");
  const g = fakeFetch(() => ok([{ type: "tool_use", name: "record_x", input: { a: "h" } }], "tool_use"));
  await callTool({ apiKey: "k", model: "claude-haiku-5-5-fb", system: "s", userContent: "u", tool, fetchImpl: g });
  assert.equal(g.calls[0].fallbacks, undefined);
  assert.equal(g.calls[0].__headers["anthropic-beta"], undefined);
});

test("An answer served by the fallback model is used and recorded", async () => {
  const f = fakeFetch(() => ({ json: { id: "msg_1", model: "claude-opus-5-5", stop_reason: "end_turn", content: [
    { type: "fallback", from: { model: "claude-sonnet-5-5-fb2" }, to: { model: "claude-opus-5-5" }, trigger: { type: "refusal", category: "general_harms" } },
    { type: "text", text: '{"a":"from fallback"}' }] } }));
  const out = await callTool({ apiKey: "k", model: "claude-sonnet-5-5-fb2", system: "s", userContent: "u", tool, fetchImpl: f });
  assert.deepEqual(out, { a: "from fallback" });
  assert.equal(ai.lastAnswer.model, "claude-opus-5-5");
  assert.equal(ai.lastAnswer.fallbackFrom, "claude-sonnet-5-5-fb2");
});

test("If the fallback setting is rejected, the request is sent again without it", async () => {
  const f = fakeFetch((b) => b.fallbacks ? refuse("fallbacks: unknown beta") : ok([{ type: "text", text: '{"a":"plain"}' }]));
  assert.deepEqual(await callTool({ apiKey: "k", model: "claude-sonnet-5-5-fb3", system: "s", userContent: "u", tool, fetchImpl: f }), { a: "plain" });
  assert.equal(f.calls.length, 2);
  assert.equal(f.calls[1].fallbacks, undefined);
});

test("If the browser blocks the fallback header, the request still goes through", async () => {
  const calls = [];
  const f = async (url, init) => {
    const body = JSON.parse(init.body); calls.push(body);
    if (init.headers["anthropic-beta"]) throw new TypeError("Failed to fetch");
    return { ok: true, status: 200, json: async () => ({ content: [{ type: "text", text: '{"a":"ok"}' }], stop_reason: "end_turn" }) };
  };
  assert.deepEqual(await callTool({ apiKey: "k", model: "claude-sonnet-5-5-cors", system: "s", userContent: "u", tool, fetchImpl: f }), { a: "ok" });
  assert.equal(calls[1].fallbacks, undefined);
});
