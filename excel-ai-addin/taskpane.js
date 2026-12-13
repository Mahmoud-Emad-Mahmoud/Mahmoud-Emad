/* Excel AI Assistant — task pane logic.
 * Personal-use prototype. No backend: the pane calls the LLM provider
 * directly from the browser with the user's own API key (localStorage only).
 * Providers: OpenAI-compatible chat-completions with tools, or Anthropic
 * Messages API with tools (needs the dangerous-direct-browser-access header).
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
      provider: s.provider || "openai",
      baseUrl: s.baseUrl || "https://api.openai.com/v1",
      model: s.model || "",
      apiKey: s.apiKey || "",
      confirmDestructive: s.confirmDestructive !== false
    };
  } catch (e) {
    return { provider: "openai", baseUrl: "https://api.openai.com/v1", model: "", apiKey: "", confirmDestructive: true };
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

async function sendRequest() {
  var input = el("input");
  var text = input.value.trim();
  if (!text) return;
  var settings = loadSettings();
  if (!settings.apiKey) {
    addMsg("error", "⚠️ Add your API key in ⚙️ Settings first. / حط مفتاح API في الإعدادات الأول.");
    el("settings").classList.remove("hidden");
    return;
  }
  input.value = "";
  addMsg("user", text);
  el("sendBtn").disabled = true;
  try {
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
  } catch (err) {
    addMsg("error", "❌ " + (err && err.message || err) +
      "\nCheck the API key, model name and base URL in Settings. Some providers block browser calls (CORS) — OpenAI and Anthropic allow them; see README.");
  } finally {
    setStatus("");
    el("sendBtn").disabled = false;
    input.focus();
  }
}

function initUi() {
  var s = loadSettings();
  el("provider").value = s.provider;
  el("baseUrl").value = s.baseUrl;
  el("model").value = s.model;
  el("apiKey").value = s.apiKey;
  el("confirmDestructive").checked = s.confirmDestructive;
  el("settingsBtn").addEventListener("click", function () {
    el("settings").classList.toggle("hidden");
  });
  el("saveSettings").addEventListener("click", function () {
    saveSettings({
      provider: el("provider").value,
      baseUrl: el("baseUrl").value.trim(),
      model: el("model").value.trim(),
      apiKey: el("apiKey").value.trim(),
      confirmDestructive: el("confirmDestructive").checked
    });
    el("settingsSaved").textContent = "Saved ✓";
  });
  el("sendBtn").addEventListener("click", sendRequest);
  el("input").addEventListener("keydown", function (e) {
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); sendRequest(); }
  });
  el("clearBtn").addEventListener("click", function () {
    history = [{ role: "system", content: SYSTEM_PROMPT }];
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
    TOOL_DEFS: TOOL_DEFS
  };
}
