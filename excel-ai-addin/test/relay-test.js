/* Mock Apps Script runtime test for relay/Code.gs. Run: node test/relay-test.js */
"use strict";
const assert = require("assert");
const fs = require("fs");
const vm = require("vm");
const path = require("path");

// --- in-memory Sheet mock ---
function makeSheet() {
  const rows = [];
  return {
    rows,
    appendRow(r) { rows.push(r.slice()); },
    setFrozenRows() {},
    getLastRow() { return rows.length; },
    getRange(row, col, numRows, numCols) {
      numRows = numRows || 1; numCols = numCols || 1;
      return {
        getValue() { return rows[row - 1][col - 1]; },
        setValue(v) { rows[row - 1][col - 1] = v; },
        getValues() {
          const out = [];
          for (let i = 0; i < numRows; i++) {
            const r = [];
            for (let j = 0; j < numCols; j++) r.push(rows[row - 1 + i][col - 1 + j]);
            out.push(r);
          }
          return out;
        }
      };
    }
  };
}

const sheet = makeSheet();
const sandbox = {
  console,
  PropertiesService: { getScriptProperties: () => ({
    getProperty: (k) => (k === "SECRET" ? "s3cret" : null) }) },
  SpreadsheetApp: { getActiveSpreadsheet: () => ({
    getSheetByName: () => (sheet.rows.length ? sheet : null),
    insertSheet: () => sheet }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  ContentService: {
    MimeType: { JSON: "JSON" },
    createTextOutput: (text) => ({ text, setMimeType() { return this; } }) }
};
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(path.join(__dirname, "..", "relay", "Code.gs"), "utf8"), sandbox);

const post = (body) => JSON.parse(sandbox.doPost(
  { postData: { contents: JSON.stringify(body) } }).text);
const get = (parameter) => JSON.parse(sandbox.doGet({ parameter }).text);

// secret gate
assert.strictEqual(post({ secret: "wrong", id: "1", prompt: "x" }).ok, false);
assert.strictEqual(get({ action: "pending", secret: "wrong" }).ok, false);
assert.strictEqual(get({ action: "ping", secret: "s3cret" }).ok, true);

// submit -> pending claim -> need_read -> read_result -> pending -> complete -> status
let r = post({ secret: "s3cret", id: "job-1", prompt: "احسب المجموع",
               context: { sheetNames: ["Log"] }, historySummary: "" });
assert.deepStrictEqual([r.ok, r.status], [true, "pending"]);
assert.strictEqual(sheet.rows[0][0], "id"); // header auto-created
assert.strictEqual(post({ secret: "s3cret", id: "job-1", prompt: "dup" }).ok, false);

r = get({ action: "pending", secret: "s3cret" });
assert.strictEqual(r.job.id, "job-1");
assert.strictEqual(r.job.prompt, "احسب المجموع");
assert.deepStrictEqual(r.job.context.sheetNames, ["Log"]);
// claimed: a second cron run gets nothing
assert.strictEqual(get({ action: "pending", secret: "s3cret" }).job, null);
assert.strictEqual(get({ action: "status", id: "job-1", secret: "s3cret" }).status, "processing");

r = post({ action: "complete", secret: "s3cret", id: "job-1", round: 0,
           status: "need_read",
           actions: [{ tool: "read_range", args: { address: "A1:B9" } }] });
assert.strictEqual(r.status, "need_read");
r = get({ action: "status", id: "job-1", secret: "s3cret" });
assert.strictEqual(r.actions[0].tool, "read_range");

r = post({ action: "read_result", secret: "s3cret", id: "job-1", round: 1,
           results: [{ tool: "read_range", result: { values: [["x", 1]] } }] });
assert.strictEqual(r.status, "pending");
r = get({ action: "pending", secret: "s3cret" });
assert.strictEqual(r.job.round, 1);
assert.strictEqual(r.job.readResults[0].results[0].result.values[0][1], 1);

r = post({ action: "complete", secret: "s3cret", id: "job-1", round: 1,
           reply: "خلصت ✅",
           actions: [{ tool: "write_range", args: { address: "C1", values: [["Total", 1]] } }] });
assert.strictEqual(r.status, "done");
r = get({ action: "status", id: "job-1", secret: "s3cret" });
assert.strictEqual(r.reply, "خلصت ✅");
assert.strictEqual(r.actions[0].args.address, "C1");
assert.strictEqual(get({ action: "status", id: "nope", secret: "s3cret" }).status, "not_found");

// fail path
post({ secret: "s3cret", id: "job-2", prompt: "x" });
post({ action: "fail", secret: "s3cret", id: "job-2", error: "boom" });
r = get({ action: "status", id: "job-2", secret: "s3cret" });
assert.deepStrictEqual([r.status, r.reply], ["error", "boom"]);

console.log("Relay tests passed ✓ (submit/claim/need_read/read_result/complete/fail)");
