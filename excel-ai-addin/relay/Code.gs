/**
 * Muse bridge relay — Google Apps Script web app.
 *
 * Queue between the Excel add-in (taskpane) and Muse (a cron job):
 *   add-in  --POST {secret,id,prompt,context,historySummary}-->  Sheet row (pending)
 *   Muse  --GET  ?action=pending&secret=...---------------->  oldest pending job
 *           (the job is claimed: status pending -> processing, so a second
 *            cron run never picks the same job; a job stuck in "processing"
 *            for >15 min is handed out again)
 *   Muse  --POST {action:"complete",secret,id,round,reply,actions}
 *           or {action:"complete",...,status:"need_read",actions:[read_range...]}
 *           or {action:"fail",secret,id,error}
 *   add-in  --GET  ?action=status&id=...&secret=...---------->  {status,reply,actions,round}
 *   add-in  --POST {action:"read_result",secret,id,round,results}
 *           (after a need_read round; status goes back to pending)
 *
 * Setup: see DEPLOY_AR.md. The shared secret lives in Script Properties
 * (Project Settings -> Script properties -> SECRET), never in this file.
 * Deploy as Web app: Execute as "Me", access "Anyone". The secret is the
 * only gate — anyone who has BOTH the /exec URL and the secret can submit
 * jobs and read results, so treat the pair like a password.
 *
 * Sheet "queue" columns:
 *   A id | B timestamp | C status | D prompt | E contextJSON | F reply |
 *   G actionsJSON | H round | I historySummary | J readResultsJSON | K updatedAt
 * Note: a Sheets cell holds max 50,000 chars — keep context/actions under that
 * (the add-in already caps the snapshot; Muse should keep actions compact).
 */

var SHEET_NAME = 'queue';
var HEADERS = ['id', 'timestamp', 'status', 'prompt', 'contextJSON', 'reply',
               'actionsJSON', 'round', 'historySummary', 'readResultsJSON', 'updatedAt'];
var COL = { id: 1, timestamp: 2, status: 3, prompt: 4, contextJSON: 5, reply: 6,
            actionsJSON: 7, round: 8, historySummary: 9, readResultsJSON: 10, updatedAt: 11 };
var STUCK_PROCESSING_MS = 15 * 60 * 1000;

function doPost(e) {
  return handle_(function () {
    var body = {};
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { return fail_('Body is not valid JSON'); }
    checkSecret_(body.secret);

    var action = body.action || 'submit';
    if (action === 'submit') return submit_(body);
    if (action === 'complete') return complete_(body);
    if (action === 'read_result') return readResult_(body);
    if (action === 'fail') return failJob_(body);
    return fail_('Unknown action: ' + action);
  });
}

function doGet(e) {
  return handle_(function () {
    var p = (e && e.parameter) || {};
    checkSecret_(p.secret);
    if (p.action === 'status') return status_(p.id);
    if (p.action === 'pending') return pending_();
    if (p.action === 'ping') return { ok: true, service: 'muse-bridge-relay' };
    return fail_('Unknown action: ' + p.action);
  });
}

/* ---------- actions ---------- */

function submit_(body) {
  if (!body.id || !body.prompt) return fail_('submit needs id and prompt');
  return withLock_(function () {
    var sheet = getSheet_();
    if (findRow_(sheet, body.id)) return fail_('Duplicate id: ' + body.id);
    var now = new Date();
    sheet.appendRow([
      String(body.id), now, 'pending', String(body.prompt),
      JSON.stringify(body.context || {}), '', '',
      Number(body.round || 0), String(body.historySummary || ''), '[]', now
    ]);
    return { ok: true, id: String(body.id), status: 'pending' };
  });
}

function complete_(body) {
  if (!body.id) return fail_('complete needs id');
  var status = body.status === 'need_read' ? 'need_read' : 'done';
  return withLock_(function () {
    var sheet = getSheet_();
    var row = findRow_(sheet, body.id);
    if (!row) return fail_('Job not found: ' + body.id);
    var actions = body.actions || [];
    sheet.getRange(row, COL.status).setValue(status);
    sheet.getRange(row, COL.reply).setValue(String(body.reply || ''));
    sheet.getRange(row, COL.actionsJSON)
         .setValue(typeof actions === 'string' ? actions : JSON.stringify(actions));
    if (typeof body.round === 'number') {
      sheet.getRange(row, COL.round).setValue(body.round);
    }
    sheet.getRange(row, COL.updatedAt).setValue(new Date());
    return { ok: true, id: String(body.id), status: status };
  });
}

function readResult_(body) {
  if (!body.id) return fail_('read_result needs id');
  return withLock_(function () {
    var sheet = getSheet_();
    var row = findRow_(sheet, body.id);
    if (!row) return fail_('Job not found: ' + body.id);
    var previous = [];
    try { previous = JSON.parse(sheet.getRange(row, COL.readResultsJSON).getValue() || '[]'); }
    catch (err) { previous = []; }
    previous.push({ round: Number(body.round || 0), results: body.results || [] });
    sheet.getRange(row, COL.readResultsJSON).setValue(JSON.stringify(previous));
    sheet.getRange(row, COL.status).setValue('pending');
    sheet.getRange(row, COL.reply).setValue('');
    sheet.getRange(row, COL.actionsJSON).setValue('');
    if (typeof body.round === 'number') {
      sheet.getRange(row, COL.round).setValue(body.round);
    }
    sheet.getRange(row, COL.updatedAt).setValue(new Date());
    return { ok: true, id: String(body.id), status: 'pending' };
  });
}

function failJob_(body) {
  if (!body.id) return fail_('fail needs id');
  return withLock_(function () {
    var sheet = getSheet_();
    var row = findRow_(sheet, body.id);
    if (!row) return fail_('Job not found: ' + body.id);
    sheet.getRange(row, COL.status).setValue('error');
    sheet.getRange(row, COL.reply).setValue(String(body.error || 'Muse reported a failure.'));
    sheet.getRange(row, COL.updatedAt).setValue(new Date());
    return { ok: true, id: String(body.id), status: 'error' };
  });
}

function status_(id) {
  if (!id) return fail_('status needs id');
  var sheet = getSheet_();
  var row = findRow_(sheet, id);
  if (!row) return { ok: false, status: 'not_found', error: 'Job not found: ' + id };
  var values = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  var actions = [];
  try { actions = JSON.parse(values[COL.actionsJSON - 1] || '[]'); }
  catch (err) { actions = []; }
  return {
    ok: true,
    id: String(values[COL.id - 1]),
    status: String(values[COL.status - 1]),
    reply: String(values[COL.reply - 1] || ''),
    actions: actions,
    round: Number(values[COL.round - 1] || 0)
  };
}

function pending_() {
  return withLock_(function () {
    var sheet = getSheet_();
    var last = sheet.getLastRow();
    if (last < 2) return { ok: true, job: null };
    var rows = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
    var now = Date.now();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var status = String(r[COL.status - 1]);
      var updated = r[COL.updatedAt - 1] instanceof Date
        ? r[COL.updatedAt - 1].getTime() : 0;
      var claimable = status === 'pending' ||
        (status === 'processing' && now - updated > STUCK_PROCESSING_MS);
      if (!claimable) continue;
      // Claim it so a concurrent cron run does not process it twice.
      sheet.getRange(i + 2, COL.status).setValue('processing');
      sheet.getRange(i + 2, COL.updatedAt).setValue(new Date());
      var context = {}, readResults = [];
      try { context = JSON.parse(r[COL.contextJSON - 1] || '{}'); } catch (err) { context = {}; }
      try { readResults = JSON.parse(r[COL.readResultsJSON - 1] || '[]'); } catch (err) { readResults = []; }
      return {
        ok: true,
        job: {
          id: String(r[COL.id - 1]),
          timestamp: r[COL.timestamp - 1] instanceof Date
            ? r[COL.timestamp - 1].toISOString() : String(r[COL.timestamp - 1]),
          prompt: String(r[COL.prompt - 1]),
          context: context,
          historySummary: String(r[COL.historySummary - 1] || ''),
          round: Number(r[COL.round - 1] || 0),
          readResults: readResults
        }
      };
    }
    return { ok: true, job: null };
  });
}

/* ---------- plumbing ---------- */

function checkSecret_(given) {
  var expected = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!expected) {
    throw new Error('SECRET script property is not set (Project Settings -> Script properties).');
  }
  if (!given || String(given) !== expected) {
    throw new Error('Bad or missing secret.');
  }
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function findRow_(sheet, id) {
  var last = sheet.getLastRow();
  if (last < 2) return 0;
  var ids = sheet.getRange(2, COL.id, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return 0;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function fail_(message) { return { ok: false, error: message }; }

function handle_(fn) {
  var out;
  try { out = fn(); }
  catch (err) { out = fail_(String(err && err.message || err)); }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
