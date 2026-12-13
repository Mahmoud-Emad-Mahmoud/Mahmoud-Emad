/* Excel AI Assistant — task pane logic.
 * Personal-use prototype, two modes:
 * 1) "Muse bridge" (default, no API key): the request + a workbook snapshot
 *    are POSTed to Mahmoud's own Google Apps Script relay (relay/Code.gs),
 *    which queues it in his Google Sheet; a Muse cron job picks it up,
 *    answers with {reply, actions}, and the pane polls for the result and
 *    executes the actions. Latency is typically 1–3 minutes. Muse sees the
 *    snapshot upfront; it may ask for extra reads via status "need_read",
 *    in which case the pane runs those read_range actions and posts the
 *    results back for the next round.
 * 2) "API key" (optional): the pane calls an LLM provider directly from the
 *    browser with the user's own key (localStorage only). Providers:
 *    OpenAI-compatible chat-completions with tools, or Anthropic Messages
 *    API with tools (needs the dangerous-direct-browser-access header).
 * Both modes share the same tool names/args and the same executor below.
 */
"use strict";

/* ---------- pure helpers (unit-tested in test/test.js) ---------- */

function parseToolArgs(raw) {
  if (raw == null) return {};
  if (typeof raw === "object") return raw;
  try { return JSON.parse(raw); } catch (e) { return { _unparsed: String(raw) }; }
}

function capValues(values, maxRows, maxCols) {
  maxRows = maxRows || 50; maxCols = maxCols || 20;
  if (!Array.isArray(values)) return [];
  return values.slice(0, maxRows).map(function (row) {
    return (Array.isArray(row) ? row : [row]).slice(0, maxCols).map(function (v) {
      if (typeof v === "string" && v.length > 200) return v.slice(0, 200) + "…";
      return v;
    });
  });
}

function normalizeValues(values) {
  // Accept [[..],[..]], [..] (one row) or a scalar; always return 2D array.
  if (!Array.isArray(values)) return [[values]];
  if (values.length === 0) return [[""]];
  if (!Array.isArray(values[0])) return [values.slice()];
  var width = Math.max.apply(null, values.map(function (r) { return r.length; }));
  return values.map(function (row) {
    var r = row.slice();
    while (r.length < width) r.push("");
    return r;
  });
}

function isNonEmpty(values) {
  return normalizeValues(values).some(function (row) {
    return row.some(function (v) { return v !== "" && v !== null && v !== undefined; });
  });
}

function buildOpenAiTools() {
  return TOOL_DEFS.map(function (t) {
    return { type: "function", function: { name: t.name, description: t.description, parameters: t.parameters } };
  });
}

function buildAnthropicTools() {
  return TOOL_DEFS.map(function (t) {
    return { name: t.name, description: t.description, input_schema: t.parameters };
  });
}

/* ---------- Muse bridge helpers (pure, unit-tested) ---------- */

function makeUuid() {
  if (typeof crypto !== "undefined" && crypto.randomUUID) return crypto.randomUUID();
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, function (c) {
    var r = (Math.random() * 16) | 0;
    return (c === "x" ? r : (r & 0x3) | 0x8).toString(16);
  });
}

function summarizeHistory(entries, maxChars) {
  maxChars = maxChars || 4000;
  var lines = (entries || []).slice(-10).map(function (e) {
    var who = e.role === "user" ? "User" : "Assistant";
    return who + ": " + String(e.content || "").slice(0, 500);
  });
  var text = lines.join("\n");
  return text.length > maxChars ? text.slice(text.length - maxChars) : text;
}

function buildBridgeContext(ctx) {
  if (!ctx || ctx.error) return ctx || {};
  return {
    sheetNames: ctx.sheets || ctx.sheetNames || [],
    activeSheet: ctx.activeSheet || null,
    usedRange: {
      address: ctx.usedRange || null,
      values: capValues(ctx.values || [], 50, 20)
    },
    selection: ctx.selection || null
  };
}

function fitBridgeContext(context, maxChars) {
  // A Google Sheets cell holds max 50,000 chars; keep the JSON safely under.
  maxChars = maxChars || 45000;
  var clone = JSON.parse(JSON.stringify(context || {}));
  function size() { return JSON.stringify(clone).length; }
  var values = clone.usedRange && clone.usedRange.values;
  if (Array.isArray(values)) {
    while (size() > maxChars && values.length > 5) {
      values = values.slice(0, Math.ceil(values.length / 2));
      clone.usedRange.values = values;
      clone.truncated = true;
    }
    if (size() > maxChars) {
      clone.usedRange.values = values.map(function (row) {
        return row.map(function (v) {
          return typeof v === "string" && v.length > 50 ? v.slice(0, 50) + "…" : v;
        });
      });
      clone.truncated = true;
    }
    if (size() > maxChars) { clone.usedRange.values = []; clone.truncated = true; }
  }
  return clone;
}

function normalizeBridgeActions(raw) {
  var list = raw;
  if (typeof list === "string") {
    try { list = JSON.parse(list || "[]"); } catch (e) { return []; }
  }
  if (!Array.isArray(list)) return [];
  return list.filter(function (a) { return a && (a.tool || a.name); })
    .map(function (a) {
      return { tool: a.tool || a.name,
               args: parseToolArgs(a.args !== undefined ? a.args
                                   : (a.arguments !== undefined ? a.arguments : a.input)) };
    });
}

function parseBridgeResponse(data) {
  if (typeof data === "string") {
    try { data = JSON.parse(data); }
    catch (e) { return { status: "error", reply: "Relay returned non-JSON: " + data.slice(0, 200), actions: [], round: 0 }; }
  }
  if (!data || typeof data !== "object") {
    return { status: "error", reply: "Empty relay response.", actions: [], round: 0 };
  }
  var status = data.status || (data.ok === false ? "error" : "done");
  return {
    status: status,
    reply: data.reply || data.error || "",
    actions: normalizeBridgeActions(
      data.actions !== undefined ? data.actions : data.actionsJSON),
    round: typeof data.round === "number" ? data.round : 0
  };
}

function bridgeStatusUrl(relayUrl, id, secret) {
  var sep = relayUrl.indexOf("?") >= 0 ? "&" : "?";
  return relayUrl + sep + "action=status&id=" + encodeURIComponent(id) +
         "&secret=" + encodeURIComponent(secret);
}

function formatElapsed(ms) {
  var s = Math.floor(ms / 1000);
  return Math.floor(s / 60) + ":" + ("0" + (s % 60)).slice(-2);
}

/* ---------- tool definitions shared by both providers ---------- */

var TOOL_DEFS = [
  { name: "read_range", description: "Read cell values/formulas from a range, e.g. A1:D20. Use before editing data you have not seen.",
    parameters: { type: "object", properties: {
      sheet: { type: "string", description: "Sheet name; omit for active sheet" },
      address: { type: "string", description: "A1-style range, e.g. A1:D20" } },
      required: ["address"] } },
  { name: "write_range", description: "Write values or formulas (strings starting with = are formulas) starting at a cell. values is a 2D array of rows.",
    parameters: { type: "object", properties: {
      sheet: { type: "string" },
      address: { type: "string", description: "Top-left cell, e.g. B2" },
      values: { type: "array", items: { type: "array", items: {} }, description: "2D array of rows" } },
      required: ["address", "values"] } },
  { name: "format_range", description: "Format a range: bold, italic, fill colour (hex like #107C41), font colour, font size, number format (e.g. #,##0.00 or 0%), borders, alignment, column width / row height autofit.",
    parameters: { type: "object", properties: {
      sheet: { type: "string" }, address: { type: "string" },
      bold: { type: "boolean" }, italic: { type: "boolean" },
      fill: { type: "string" }, fontColor: { type: "string" },
      fontSize: { type: "number" }, numberFormat: { type: "string" },
      borders: { type: "boolean" },
      horizontalAlignment: { type: "string", enum: ["Left", "Center", "Right"] },
      autofitColumns: { type: "boolean" } },
      required: ["address"] } },
  { name: "add_sheet", description: "Add a new worksheet with the given name (or rename-safe unique name).",
    parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"] } },
  { name: "create_table", description: "Turn a range with headers into an Excel Table (banded, filterable).",
    parameters: { type: "object", properties: {
      sheet: { type: "string" }, address: { type: "string" },
      name: { type: "string", description: "Table name, no spaces" } },
      required: ["address"] } },
  { name: "add_chart", description: "Add a chart from a data range (include headers/labels). Types: ColumnClustered, BarClustered, Line, Pie, Scatter.",
    parameters: { type: "object", properties: {
      sheet: { type: "string" },
      type: { type: "string", enum: ["ColumnClustered", "BarClustered", "Line", "Pie", "Scatter"] },
      sourceAddress: { type: "string" }, title: { type: "string" },
      position: { type: "string", description: "Top-left cell for the chart, e.g. F2" } },
      required: ["type", "sourceAddress"] } },
  { name: "sort_range", description: "Sort a range by a column (1-based within the range). Set hasHeaders true to keep the header row.",
    parameters: { type: "object", properties: {
      sheet: { type: "string" }, address: { type: "string" },
      columnIndex: { type: "number" }, ascending: { type: "boolean" },
      hasHeaders: { type: "boolean" } },
      required: ["address", "columnIndex"] } },
  { name: "auto_filter", description: "Apply AutoFilter dropdowns to a header range.",
    parameters: { type: "object", properties: {
      sheet: { type: "string" }, address: { type: "string" } },
      required: ["address"] } },
  { name: "clear_range", description: "Clear contents (and optionally formats) of a range. Destructive.",
    parameters: { type: "object", properties: {
      sheet: { type: "string" }, address: { type: "string" },
      formatsToo: { type: "boolean" } },
      required: ["address"] } }
];

var SYSTEM_PROMPT =
  "You are an AI assistant living in a sidebar inside Microsoft Excel, helping Mahmoud, " +
  "a Senior Electrical Maintenance Engineer. The user writes in Egyptian Arabic or English — " +
  "reply in the same language as the user, briefly and practically.\n" +
  "You can read and edit the workbook ONLY through the provided tools. Plan, then call tools; " +
  "after tool results, continue until the request is fully done, then summarise what you changed.\n" +
  "Rules: prefer formulas over hard-coded results when the user asks for calculations; keep headers " +
  "bold with a fill when creating tables; autofit columns after writing; never invent data the user " +
  "did not give (use clearly-labelled sample data only if asked); if a request is ambiguous, make " +
  "the most sensible choice and say what you assumed. Workbook context (sheet names, used range " +
  "values, selection) is provided with each user message; call read_range for anything beyond it.";

/* ---------- settings ---------- */

var SETTINGS_KEY = "excelAiAddin.settings.v1";
function loadSettings() {
  try {
    var s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}");
    return {
      mode: s.mode === "api" ? "api" : "bridge", // default: Muse bridge
      relayUrl: s.relayUrl || "",
      relaySecret: s.relaySecret || "",
      provider: s.provider || "openai",
      baseUrl: s.baseUrl || "https://api.openai.com/v1",
      model: s.model || "",
      apiKey: s.apiKey || "",
      confirmDestructive: s.confirmDestructive !== false
    };
  } catch (e) {
    return { mode: "bridge", relayUrl: "", relaySecret: "", provider: "openai",
             baseUrl: "https://api.openai.com/v1", model: "", apiKey: "",
             confirmDestructive: true };
  }
}
function saveSettings(s) { localStorage.setItem(SETTINGS_KEY, JSON.stringify(s)); }

/* ---------- Excel execution ---------- */

function getSheet(context, name) {
  return name ? context.workbook.worksheets.getItem(name)
              : context.workbook.worksheets.getActiveWorksheet();
}

function confirmAction(message) {
  var s = loadSettings();
  if (!s.confirmDestructive) return true;
  return window.confirm(message + "\n\nProceed? / أكمل؟  (Ctrl+Z in Excel undoes this)");
}

async function executeTool(name, args) {
  return Excel.run(async function (context) {
    var sheet, range, values;
    switch (name) {
      case "read_range": {
        sheet = getSheet(context, args.sheet);
        range = sheet.getRange(args.address);
        range.load(["values", "formulas", "address"]);
        await context.sync();
        return { address: range.address, values: capValues(range.values, 100, 30) };
      }
      case "write_range": {
        sheet = getSheet(context, args.sheet);
        values = normalizeValues(args.values);
        var start = sheet.getRange(args.address);
        range = start.getResizedRange(values.length - 1, values[0].length - 1);
        range.load(["values", "address"]);
        await context.sync();
        if (isNonEmpty(range.values) &&
            !confirmAction("Overwrite non-empty cells at " + range.address + "?")) {
          return { cancelled: true, reason: "User declined overwrite at " + range.address };
        }
        range.values = values;
        await context.sync();
        return { written: range.address, rows: values.length, cols: values[0].length };
      }
      case "format_range": {
        sheet = getSheet(context, args.sheet);
        range = sheet.getRange(args.address);
        if (args.bold !== undefined) range.format.font.bold = !!args.bold;
        if (args.italic !== undefined) range.format.font.italic = !!args.italic;
        if (args.fill) range.format.fill.color = args.fill;
        if (args.fontColor) range.format.font.color = args.fontColor;
        if (args.fontSize) range.format.font.size = args.fontSize;
        if (args.numberFormat) range.numberFormat = [[args.numberFormat]];
        if (args.horizontalAlignment) range.format.horizontalAlignment = args.horizontalAlignment;
        if (args.borders) {
          ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"]
            .forEach(function (edge) {
              var b = range.format.borders.getItem(edge);
              b.style = "Continuous"; b.weight = "Thin"; b.color = "#B0B0B0";
            });
        }
        if (args.autofitColumns) range.format.autofitColumns();
        await context.sync();
        return { formatted: args.address };
      }
      case "add_sheet": {
        var existing = context.workbook.worksheets;
        existing.load("items/name");
        await context.sync();
        var names = existing.items.map(function (w) { return w.name; });
        var finalName = args.name, n = 2;
        while (names.indexOf(finalName) >= 0) { finalName = args.name + " " + n; n++; }
        var ws = existing.add(finalName);
        ws.activate();
        await context.sync();
        return { sheet: finalName };
      }
      case "create_table": {
        sheet = getSheet(context, args.sheet);
        var table = sheet.tables.add(args.address, true);
        if (args.name) { try { table.name = args.name.replace(/\s+/g, "_"); } catch (e) { /* keep default */ } }
        table.style = "TableStyleMedium9";
        await context.sync();
        return { table: args.address };
      }
      case "add_chart": {
        sheet = getSheet(context, args.sheet);
        var chart = sheet.charts.add(args.type, sheet.getRange(args.sourceAddress), "Auto");
        if (args.title) chart.title.text = args.title;
        chart.setPosition(args.position || "F2");
        chart.width = 520; chart.height = 300;
        await context.sync();
        return { chart: args.type, source: args.sourceAddress };
      }
      case "sort_range": {
        sheet = getSheet(context, args.sheet);
        range = sheet.getRange(args.address);
        range.sort.apply([{ key: (args.columnIndex || 1) - 1, ascending: args.ascending !== false }],
                         !!args.hasHeaders);
        await context.sync();
        return { sorted: args.address };
      }
      case "auto_filter": {
        sheet = getSheet(context, args.sheet);
        sheet.autoFilter.apply(sheet.getRange(args.address));
        await context.sync();
        return { filter: args.address };
      }
      case "clear_range": {
        if (!confirmAction("Clear range " + args.address + "?")) {
          return { cancelled: true, reason: "User declined clear of " + args.address };
        }
        sheet = getSheet(context, args.sheet);
        sheet.getRange(args.address).clear(args.formatsToo ? "All" : "Contents");
        await context.sync();
        return { cleared: args.address };
      }
      default:
        return { error: "Unknown tool: " + name };
    }
  });
}

async function getWorkbookContext() {
  try {
    return await Excel.run(async function (context) {
      var sheets = context.workbook.worksheets;
      sheets.load("items/name");
      var active = sheets.getActiveWorksheet();
      active.load("name");
      var used = active.getUsedRangeOrNullObject();
      used.load(["values", "address", "isNullObject"]);
      var sel = context.workbook.getSelectedRange();
      sel.load("address");
      await context.sync();
      return {
        sheets: sheets.items.map(function (w) { return w.name; }),
        activeSheet: active.name,
        selection: sel.address,
        usedRange: used.isNullObject ? null : used.address,
        values: used.isNullObject ? [] : capValues(used.values, 50, 20)
      };
    });
  } catch (e) {
    return { error: "Could not read workbook context: " + e.message };
  }
}

/* ---------- LLM providers ---------- */

async function callOpenAi(settings, messages) {
  var base = (settings.baseUrl || "https://api.openai.com/v1").replace(/\/+$/, "");
  var res = await fetch(base + "/chat/completions", {
    method: "POST",
    headers: { "Content-Type": "application/json", "Authorization": "Bearer " + settings.apiKey },
    body: JSON.stringify({
      model: settings.model || "gpt-4o-mini",
      messages: messages,
      tools: buildOpenAiTools(),
      tool_choice: "auto"
    })
  });
  var data = await res.json().catch(function () { return {}; });
  if (!res.ok) throw new Error("API error " + res.status + ": " + ((data.error && data.error.message) || res.statusText));
  return data.choices[0].message;
}

async function callAnthropic(settings, messages) {
  // Convert OpenAI-style history to Anthropic format.
  var system = "", converted = [];
  messages.forEach(function (m) {
    if (m.role === "system") { system = m.content; return; }
    if (m.role === "tool") {
      converted.push({ role: "user", content: [{ type: "tool_result", tool_use_id: m.tool_call_id, content: m.content }] });
      return;
    }
    if (m.role === "assistant" && m.tool_calls) {
      var blocks = [];
      if (m.content) blocks.push({ type: "text", text: m.content });
      m.tool_calls.forEach(function (tc) {
        blocks.push({ type: "tool_use", id: tc.id, name: tc.function.name, input: parseToolArgs(tc.function.arguments) });
      });
      converted.push({ role: "assistant", content: blocks });
      return;
    }
    converted.push({ role: m.role, content: m.content });
  });
  var res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-api-key": settings.apiKey,
      "anthropic-version": "2023-06-01",
      "anthropic-dangerous-direct-browser-access": "true"
    },
    body: JSON.stringify({
      model: settings.model || "claude-sonnet-4-5",
      max_tokens: 4096,
      system: system,
      messages: converted,
      tools: buildAnthropicTools()
    })
  });
  var data = await res.json().catch(function () { return {}; });
  if (!res.ok) throw new Error("API error " + res.status + ": " + ((data.error && data.error.message) || res.statusText));
  // Normalise back to OpenAI-style assistant message.
  var text = "", toolCalls = [];
  (data.content || []).forEach(function (block) {
    if (block.type === "text") text += block.text;
    if (block.type === "tool_use") {
      toolCalls.push({ id: block.id, type: "function",
        function: { name: block.name, arguments: JSON.stringify(block.input || {}) } });
    }
  });
  var msg = { role: "assistant", content: text || null };
  if (toolCalls.length) msg.tool_calls = toolCalls;
  return msg;
}

/* ---------- Muse bridge client (relay polling) ---------- */

function defaultSleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

async function relayPost(settings, payload, fetchImpl) {
  // text/plain keeps this a "simple" request: no CORS preflight, which
  // Apps Script web apps cannot answer. Body is still JSON text.
  var res = await fetchImpl(settings.relayUrl, {
    method: "POST",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify(payload)
  });
  var text = await res.text();
  var data = null;
  try { data = JSON.parse(text); } catch (e) { /* handled below */ }
  if (!res.ok || !data) {
    throw new Error("Relay POST failed (HTTP " + res.status + "): " + text.slice(0, 200) +
      " — check the relay URL is the /exec web-app URL and access is 'Anyone'.");
  }
  return data;
}

async function relayGetStatus(settings, id, fetchImpl) {
  var res = await fetchImpl(bridgeStatusUrl(settings.relayUrl, id, settings.relaySecret),
                            { method: "GET" });
  var text = await res.text();
  var data = null;
  try { data = JSON.parse(text); } catch (e) { /* handled below */ }
  if (!res.ok || !data) {
    throw new Error("Relay status failed (HTTP " + res.status + "): " + text.slice(0, 200));
  }
  return data;
}

/* Submit one bridge job and poll until done / error / timeout.
 * hooks (all optional, injectable for tests): fetchImpl, sleep, now,
 * pollMs, timeoutMs, maxRounds, onStatus(elapsedMs),
 * executeReads(actions) -> results, isCancelled() -> bool.
 * Resolves with parseBridgeResponse(...) for status done/error/not_found. */
async function runBridgeJob(settings, payload, hooks) {
  hooks = hooks || {};
  var fetchImpl = hooks.fetchImpl || fetch;
  var sleep = hooks.sleep || defaultSleep;
  var now = hooks.now || Date.now;
  var pollMs = hooks.pollMs || 5000;
  var timeoutMs = hooks.timeoutMs || 10 * 60 * 1000;
  var maxRounds = hooks.maxRounds || 5;
  var onStatus = hooks.onStatus || function () {};
  var executeReads = hooks.executeReads || async function () { return []; };
  var isCancelled = hooks.isCancelled || function () { return false; };

  var submitted = await relayPost(settings, payload, fetchImpl);
  if (submitted.ok === false) {
    throw new Error("Relay rejected the job: " + (submitted.error || "unknown error") +
      " (secret mismatch?)");
  }

  var start = now();
  var handledNeedReadRound = -1;
  var consecutiveErrors = 0;
  while (true) {
    if (isCancelled()) {
      var cancelErr = new Error("Cancelled. The job may still finish in the relay Sheet; it just won't be applied here.");
      cancelErr.cancelled = true;
      throw cancelErr;
    }
    var elapsed = now() - start;
    if (elapsed > timeoutMs) {
      throw new Error("Timed out after " + formatElapsed(timeoutMs) +
        " waiting for Muse (job " + payload.id + "). Check the relay Sheet's " +
        "'queue' tab and that the Muse cron is running, then resend.");
    }
    onStatus(elapsed);
    var parsed;
    try {
      parsed = parseBridgeResponse(await relayGetStatus(settings, payload.id, fetchImpl));
      consecutiveErrors = 0;
    } catch (err) {
      consecutiveErrors++;
      if (consecutiveErrors >= 5) throw err;
      await sleep(pollMs);
      continue;
    }
    if (parsed.status === "done" || parsed.status === "error" ||
        parsed.status === "not_found") {
      return parsed;
    }
    if (parsed.status === "need_read" && parsed.round !== handledNeedReadRound) {
      handledNeedReadRound = parsed.round;
      var nextRound = parsed.round + 1;
      if (nextRound > maxRounds) {
        throw new Error("Muse asked for more than " + maxRounds +
          " read rounds; stopping. Ask again with a narrower request.");
      }
      var results = await executeReads(parsed.actions);
      var ack = await relayPost(settings, {
        action: "read_result", secret: settings.relaySecret, id: payload.id,
        round: nextRound, results: results
      }, fetchImpl);
      if (ack.ok === false) {
        throw new Error("Relay rejected read results: " + (ack.error || "unknown error"));
      }
      continue; // poll again right away; status is back to pending
    }
    // pending / processing / need_read already handled: wait and re-poll.
    await sleep(pollMs);
  }
}

/* ---------- agent loop + UI ---------- */

var history = [{ role: "system", content: SYSTEM_PROMPT }];

function el(id) { return document.getElementById(id); }
function addMsg(cls, text) {
  var div = document.createElement("div");
  div.className = "msg " + cls;
  div.textContent = text;
  el("chat").appendChild(div);
  el("chat").scrollTop = el("chat").scrollHeight;
  return div;
}
function setStatus(text) {
  var s = el("status");
  if (!text) { s.classList.add("hidden"); return; }
  s.textContent = text; s.classList.remove("hidden");
}

var summaryHistory = []; // user/assistant turns, summarised for bridge jobs
var bridgeCancelled = false;

async function executeBridgeReads(actions) {
  var results = [];
  for (var i = 0; i < actions.length; i++) {
    var a = actions[i];
    addMsg("action", "🔧 " + a.tool + " " + JSON.stringify(a.args).slice(0, 300));
    var result;
    if (a.tool !== "read_range") {
      result = { error: "Only read_range is allowed in a need_read round; got " + a.tool };
    } else {
      try { result = await executeTool(a.tool, a.args); }
      catch (err) { result = { error: String(err && err.message || err) }; }
    }
    results.push({ tool: a.tool, args: a.args, result: result });
  }
  return results;
}

async function sendViaBridge(text, settings) {
  setStatus("Reading workbook… / بقرأ الشيت…");
  var ctx = await getWorkbookContext();
  var payload = {
    secret: settings.relaySecret,
    id: makeUuid(),
    prompt: text,
    context: fitBridgeContext(buildBridgeContext(ctx)),
    historySummary: summarizeHistory(summaryHistory)
  };
  bridgeCancelled = false;
  el("cancelBtn").classList.remove("hidden");
  var result;
  try {
    result = await runBridgeJob(settings, payload, {
      onStatus: function (elapsed) {
        setStatus("🤖 Muse is working… / ميوز شغال على طلبك… (" +
          formatElapsed(elapsed) + ") — عادةً ١–٣ دقايق");
      },
      executeReads: executeBridgeReads,
      isCancelled: function () { return bridgeCancelled; }
    });
  } finally {
    el("cancelBtn").classList.add("hidden");
  }
  if (result.status !== "done") {
    addMsg("error", "❌ " + (result.reply ||
      ("Bridge job ended with status: " + result.status)));
    return;
  }
  var failures = [];
  for (var i = 0; i < result.actions.length; i++) {
    var a = result.actions[i];
    addMsg("action", "🔧 " + a.tool + " " + JSON.stringify(a.args).slice(0, 300));
    try {
      var out = await executeTool(a.tool, a.args);
      if (out && out.error) failures.push(a.tool + ": " + out.error);
      if (out && out.cancelled) failures.push(a.tool + ": " + (out.reason || "cancelled"));
    } catch (err) {
      failures.push(a.tool + ": " + String(err && err.message || err));
    }
  }
  var reply = result.reply || "(done)";
  if (failures.length) reply += "\n⚠️ Some actions failed: " + failures.join("; ");
  addMsg("assistant", reply);
  summaryHistory.push({ role: "user", content: text });
  summaryHistory.push({ role: "assistant", content: reply });
}

async function sendViaApi(text, settings) {
  setStatus("Reading workbook… / بقرأ الشيت…");
  var ctx = await getWorkbookContext();
  history.push({ role: "user",
    content: text + "\n\n[Workbook context]\n" + JSON.stringify(ctx) });
  for (var step = 0; step < 12; step++) {
    setStatus("Thinking… / بفكر… (step " + (step + 1) + ")");
    var msg = settings.provider === "anthropic"
      ? await callAnthropic(settings, history)
      : await callOpenAi(settings, history);
    history.push(msg);
    if (!msg.tool_calls || !msg.tool_calls.length) {
      addMsg("assistant", msg.content || "(done)");
      summaryHistory.push({ role: "user", content: text });
      summaryHistory.push({ role: "assistant", content: msg.content || "(done)" });
      break;
    }
    if (msg.content) addMsg("assistant", msg.content);
    for (var i = 0; i < msg.tool_calls.length; i++) {
      var tc = msg.tool_calls[i];
      var args = parseToolArgs(tc.function.arguments);
      addMsg("action", "🔧 " + tc.function.name + " " + JSON.stringify(args).slice(0, 300));
      var result;
      try { result = await executeTool(tc.function.name, args); }
      catch (err) { result = { error: String(err && err.message || err) }; }
      history.push({ role: "tool", tool_call_id: tc.id, content: JSON.stringify(result) });
    }
    if (step === 11) addMsg("assistant", "Stopped after 12 tool steps — ask me to continue if needed.");
  }
}

async function sendRequest() {
  var input = el("input");
  var text = input.value.trim();
  if (!text) return;
  var settings = loadSettings();
  if (settings.mode === "bridge") {
    if (!settings.relayUrl || !settings.relaySecret) {
      addMsg("error", "⚠️ Add the relay URL + shared secret in ⚙️ Settings first " +
        "(one-time setup: relay/DEPLOY_AR.md). / حط رابط الريلاي والسيكرت في الإعدادات الأول.");
      el("settings").classList.remove("hidden");
      return;
    }
    if (!/^https:\/\//.test(settings.relayUrl)) {
      addMsg("error", "⚠️ Relay URL must be the https://script.google.com/…/exec web-app URL.");
      el("settings").classList.remove("hidden");
      return;
    }
  } else if (!settings.apiKey) {
    addMsg("error", "⚠️ Add your API key in ⚙️ Settings first, or switch to Muse bridge mode. / حط مفتاح API أو اختار وضع Muse bridge.");
    el("settings").classList.remove("hidden");
    return;
  }
  input.value = "";
  addMsg("user", text);
  el("sendBtn").disabled = true;
  try {
    if (settings.mode === "bridge") await sendViaBridge(text, settings);
    else await sendViaApi(text, settings);
  } catch (err) {
    if (err && err.cancelled) {
      addMsg("assistant", "⏹ " + err.message);
    } else if (settings.mode === "bridge") {
      addMsg("error", "❌ " + (err && err.message || err) +
        "\nCheck the relay URL + secret in Settings and relay/DEPLOY_AR.md troubleshooting.");
    } else {
      addMsg("error", "❌ " + (err && err.message || err) +
        "\nCheck the API key, model name and base URL in Settings. Some providers block browser calls (CORS) — OpenAI and Anthropic allow them; see README.");
    }
  } finally {
    setStatus("");
    el("sendBtn").disabled = false;
    input.focus();
  }
}

function refreshModeVisibility() {
  var bridge = el("mode").value === "bridge";
  el("bridgeSettings").classList.toggle("hidden", !bridge);
  el("apiSettings").classList.toggle("hidden", bridge);
}

function initUi() {
  var s = loadSettings();
  el("mode").value = s.mode;
  el("relayUrl").value = s.relayUrl;
  el("relaySecret").value = s.relaySecret;
  el("provider").value = s.provider;
  el("baseUrl").value = s.baseUrl;
  el("model").value = s.model;
  el("apiKey").value = s.apiKey;
  el("confirmDestructive").checked = s.confirmDestructive;
  refreshModeVisibility();
  el("mode").addEventListener("change", refreshModeVisibility);
  el("settingsBtn").addEventListener("click", function () {
    el("settings").classList.toggle("hidden");
  });
  el("saveSettings").addEventListener("click", function () {
    saveSettings({
      mode: el("mode").value,
      relayUrl: el("relayUrl").value.trim(),
      relaySecret: el("relaySecret").value.trim(),
      provider: el("provider").value,
      baseUrl: el("baseUrl").value.trim(),
      model: el("model").value.trim(),
      apiKey: el("apiKey").value.trim(),
      confirmDestructive: el("confirmDestructive").checked
    });
    el("settingsSaved").textContent = "Saved ✓";
  });
  el("sendBtn").addEventListener("click", sendRequest);
  el("cancelBtn").addEventListener("click", function () { bridgeCancelled = true; });
  el("input").addEventListener("keydown", function (e) {
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); sendRequest(); }
  });
  el("clearBtn").addEventListener("click", function () {
    history = [{ role: "system", content: SYSTEM_PROMPT }];
    summaryHistory = [];
    el("chat").innerHTML = "";
    addMsg("assistant", "Chat cleared. / اتمسحت المحادثة.");
  });
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(function () { initUi(); });
} else if (typeof document !== "undefined") {
  document.addEventListener("DOMContentLoaded", initUi);
}

/* Node export for unit tests (ignored in the browser). */
if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    parseToolArgs: parseToolArgs, capValues: capValues,
    normalizeValues: normalizeValues, isNonEmpty: isNonEmpty,
    buildOpenAiTools: buildOpenAiTools, buildAnthropicTools: buildAnthropicTools,
    makeUuid: makeUuid, summarizeHistory: summarizeHistory,
    buildBridgeContext: buildBridgeContext, fitBridgeContext: fitBridgeContext,
    normalizeBridgeActions: normalizeBridgeActions,
    parseBridgeResponse: parseBridgeResponse, bridgeStatusUrl: bridgeStatusUrl,
    formatElapsed: formatElapsed, runBridgeJob: runBridgeJob,
    TOOL_DEFS: TOOL_DEFS
  };
}
