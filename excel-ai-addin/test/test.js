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

console.log("All tests passed ✓ (" + names.length + " tools)");
