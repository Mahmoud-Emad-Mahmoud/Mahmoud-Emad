/* Unit tests with a mock LLM tool-call. Run: node test/test.js */
"use strict";
const assert = require("assert");
const m = require("../taskpane.js");

// parseToolArgs
assert.deepStrictEqual(m.parseToolArgs('{"address":"A1"}'), { address: "A1" });
assert.deepStrictEqual(m.parseToolArgs({ a: 1 }), { a: 1 });
assert.deepStrictEqual(m.parseToolArgs(null), {});
assert.deepStrictEqual(m.parseToolArgs("not json"), { _unparsed: "not json" });

// normalizeValues
assert.deepStrictEqual(m.normalizeValues([[1, 2], [3]]), [[1, 2], [3, ""]]);
assert.deepStrictEqual(m.normalizeValues([1, 2]), [[1, 2]]);
assert.deepStrictEqual(m.normalizeValues("=SUM(A1:A5)"), [["=SUM(A1:A5)"]]);

// isNonEmpty
assert.strictEqual(m.isNonEmpty([["", null]]), false);
assert.strictEqual(m.isNonEmpty([["", "x"]]), true);

// capValues
const big = Array.from({ length: 80 }, () => Array.from({ length: 30 }, () => "v"));
const capped = m.capValues(big, 50, 20);
assert.strictEqual(capped.length, 50);
assert.strictEqual(capped[0].length, 20);

// tool schemas for both providers
const openai = m.buildOpenAiTools();
const anthropic = m.buildAnthropicTools();
assert.strictEqual(openai.length, m.TOOL_DEFS.length);
assert.strictEqual(anthropic.length, m.TOOL_DEFS.length);
openai.forEach(t => { assert.strictEqual(t.type, "function"); assert.ok(t.function.name); });
anthropic.forEach(t => { assert.ok(t.name && t.input_schema); });
const names = m.TOOL_DEFS.map(t => t.name);
["read_range","write_range","format_range","add_sheet","create_table",
 "add_chart","sort_range","auto_filter","clear_range"].forEach(n =>
  assert.ok(names.includes(n), "missing tool " + n));

// mock LLM response -> parsed tool call round-trip
const mock = { tool_calls: [{ id: "call_1", type: "function",
  function: { name: "write_range",
    arguments: JSON.stringify({ address: "A10", values: [["Total", "=SUM(F2:F9)"]] }) } }] };
const args = m.parseToolArgs(mock.tool_calls[0].function.arguments);
assert.strictEqual(args.address, "A10");
assert.deepStrictEqual(m.normalizeValues(args.values), [["Total", "=SUM(F2:F9)"]]);

/* ---------- Muse bridge ---------- */

// buildBridgeContext / fitBridgeContext
const bctx = m.buildBridgeContext({ sheets: ["Log", "Prompts"], activeSheet: "Log",
  usedRange: "Log!A1:B2", values: [["a", "b"], [1, 2]], selection: "Log!A1" });
assert.deepStrictEqual(bctx.sheetNames, ["Log", "Prompts"]);
assert.strictEqual(bctx.usedRange.address, "Log!A1:B2");
assert.deepStrictEqual(bctx.usedRange.values, [["a", "b"], [1, 2]]);
const huge = { sheetNames: ["S"], activeSheet: "S", selection: null,
  usedRange: { address: "A1:T50",
    values: Array.from({ length: 50 }, () => Array.from({ length: 20 }, () => "x".repeat(200))) } };
const fitted = m.fitBridgeContext(huge);
assert.ok(JSON.stringify(fitted).length <= 45000, "fitted context too big");
assert.strictEqual(fitted.truncated, true);

// summarizeHistory / bridgeStatusUrl / formatElapsed / makeUuid
assert.ok(m.summarizeHistory([{ role: "user", content: "hi" }]).includes("User: hi"));
assert.strictEqual(
  m.bridgeStatusUrl("https://script.google.com/macros/s/X/exec", "a b", "s&1"),
  "https://script.google.com/macros/s/X/exec?action=status&id=a%20b&secret=s%261");
assert.strictEqual(m.formatElapsed(125000), "2:05");
assert.ok(/^[0-9a-f-]{36}$/.test(m.makeUuid()));

// parseBridgeResponse: actions as array, as actionsJSON string, name/input aliases
let parsed = m.parseBridgeResponse({ status: "done", reply: "تم",
  actions: [{ tool: "write_range", args: { address: "A1", values: [[1]] } }] });
assert.strictEqual(parsed.status, "done");
assert.strictEqual(parsed.actions[0].tool, "write_range");
parsed = m.parseBridgeResponse({ status: "need_read", round: 0,
  actionsJSON: JSON.stringify([{ name: "read_range", input: { address: "A1:B9" } }]) });
assert.strictEqual(parsed.actions[0].tool, "read_range");
assert.strictEqual(parsed.actions[0].args.address, "A1:B9");
assert.strictEqual(m.parseBridgeResponse("not json").status, "error");
assert.strictEqual(m.parseBridgeResponse({ ok: false, error: "Bad secret" }).status, "error");

// runBridgeJob with a mock relay: submit -> pending -> need_read -> read_result -> done
(async () => {
  const calls = [];
  let statusCalls = 0;
  const mockFetch = async (url, opts) => {
    const reply = (obj) => ({ ok: true, status: 200, text: async () => JSON.stringify(obj) });
    if (opts && opts.method === "POST") {
      assert.strictEqual(opts.headers["Content-Type"], "text/plain;charset=utf-8",
        "POST must be text/plain to avoid CORS preflight");
      const body = JSON.parse(opts.body);
      calls.push(body);
      return reply({ ok: true, id: body.id, status: "pending" });
    }
    statusCalls++;
    assert.ok(url.includes("action=status"), "poll URL: " + url);
    if (statusCalls === 1) return reply({ ok: true, status: "pending", round: 0 });
    if (statusCalls === 2) return reply({ ok: true, status: "processing", round: 0 });
    if (statusCalls === 3) return reply({ ok: true, status: "need_read", round: 0,
      actions: [{ tool: "read_range", args: { address: "A1:B9" } }] });
    return reply({ ok: true, status: "done", round: 1, reply: "خلصت ✅",
      actions: [{ tool: "write_range", args: { address: "C1", values: [["Total", "=SUM(B2:B9)"]] } },
                { tool: "format_range", args: { address: "C1:D1", bold: true } }] });
  };
  let t = 0;
  const settings = { relayUrl: "https://script.google.com/macros/s/X/exec", relaySecret: "s3cret" };
  const payload = { secret: "s3cret", id: "job-1", prompt: "احسب المجموع",
    context: bctx, historySummary: "" };
  const result = await m.runBridgeJob(settings, payload, {
    fetchImpl: mockFetch, sleep: async () => {}, now: () => (t += 1000),
    pollMs: 1, timeoutMs: 600000,
    executeReads: async (actions) => {
      assert.strictEqual(actions[0].tool, "read_range");
      return [{ tool: "read_range", args: actions[0].args,
                result: { address: "Log!A1:B9", values: [["x", 1]] } }];
    }
  });
  assert.strictEqual(result.status, "done");
  assert.strictEqual(result.reply, "خلصت ✅");
  assert.strictEqual(result.actions.length, 2);
  assert.strictEqual(calls.length, 2); // submit + read_result
  assert.strictEqual(calls[0].prompt, "احسب المجموع");
  assert.strictEqual(calls[1].action, "read_result");
  assert.strictEqual(calls[1].round, 1);
  assert.strictEqual(calls[1].results[0].result.values[0][1], 1);

  // timeout: status never leaves pending
  let t2 = 0;
  await assert.rejects(
    m.runBridgeJob(settings, { secret: "s3cret", id: "job-2", prompt: "x" }, {
      fetchImpl: async (url, opts) => ({ ok: true, status: 200,
        text: async () => JSON.stringify(opts && opts.method === "POST"
          ? { ok: true } : { ok: true, status: "pending", round: 0 }) }),
      sleep: async () => {}, now: () => (t2 += 100), pollMs: 1, timeoutMs: 250
    }), /Timed out/);

  // bad secret on submit surfaces immediately
  await assert.rejects(
    m.runBridgeJob(settings, { secret: "wrong", id: "job-3", prompt: "x" }, {
      fetchImpl: async () => ({ ok: true, status: 200,
        text: async () => JSON.stringify({ ok: false, error: "Bad or missing secret." }) }),
      sleep: async () => {}
    }), /secret/);

  console.log("All tests passed ✓ (" + names.length + " tools + bridge mock flow)");
})().catch((e) => { console.error(e); process.exit(1); });
