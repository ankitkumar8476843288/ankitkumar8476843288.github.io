/**
 * AI ExamGuru — FREE Google Sheets Cloud Sync + Secure Gemini AI Proxy
 * =====================================================================
 * SETUP (3 Minutes — 100% Free, keeps your Gemini API Key hidden!):
 *
 * 1. Go to https://sheets.google.com and create a NEW blank Sheet
 *    (name it: "AI ExamGuru Answers").
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any sample code and paste THIS ENTIRE FILE. Click Save (Ctrl+S).
 * 4. (Optional for Live AI Solve without exposing API key in HTML):
 *    Click Project Settings (gear icon) -> Script Properties -> Add script property:
 *      Property: GEMINI_API_KEY
 *      Value:    <your key from https://aistudio.google.com/apikey>
 *    (Optional) Add:
 *      Property: DAILY_AI_LIMIT   Value: 200
 *      Property: GEMINI_MODEL     Value: gemini-helium
 * 5. Click Deploy -> New deployment -> Select type: Web app
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy -> Authorize access -> Copy the Web App URL (ends with /exec).
 * 6. Paste that /exec URL in AI ExamGuru Admin -> Cloud Sync URL (or share it
 *    so it can be linked directly for ALL students!).
 */

var SHEET_NAME = 'Answers';

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['id', 'chapter', 'q', 'ans', 'ansText', 'exp_hi_json', 'exp_en_json', 'source', 'updated_at']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAllRows_() {
  var sh = getOrCreateSheet_();
  var vals = sh.getDataRange().getValues();
  var map = {};
  for (var i = 1; i < vals.length; i++) {
    var row = vals[i];
    var id = String(row[0] || '').trim();
    if (!id) continue;
    var ans = row[3] === '' || row[3] === null ? null : Number(row[3]);
    if (isNaN(ans)) ans = null;
    var expHi = {};
    var expEn = {};
    try { if (row[5]) expHi = JSON.parse(String(row[5])); } catch (e) {}
    try { if (row[6]) expEn = JSON.parse(String(row[6])); } catch (e) {}
    map[id] = {
      id: id,
      chapter: String(row[1] || ''),
      q: String(row[2] || ''),
      ans: ans,
      ansText: String(row[4] || ''),
      exp_hi: expHi,
      exp: expEn,
      source: String(row[7] || 'cloud'),
      updated_at: String(row[8] || '')
    };
  }
  return map;
}

function upsertRow_(entry) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getOrCreateSheet_();
    var vals = sh.getDataRange().getValues();
    var targetId = String(entry.id || '').trim();
    if (!targetId) throw new Error('Missing question id');
    var rowIdx = -1;
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === targetId) {
        rowIdx = i + 1;
        break;
      }
    }
    var rowData = [
      targetId,
      String(entry.chapter || '').slice(0, 120),
      String(entry.q || '').slice(0, 1500),
      (typeof entry.ans === 'number' && entry.ans >= 0 && entry.ans <= 4) ? entry.ans : '',
      String(entry.ansText || '').slice(0, 300),
      JSON.stringify(entry.exp_hi || {}),
      JSON.stringify(entry.exp || entry.exp_en || {}),
      String(entry.source || 'student'),
      new Date().toISOString()
    ];
    if (rowIdx !== -1) {
      sh.getRange(rowIdx, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sh.appendRow(rowData);
    }
    return { ok: true, id: targetId };
  } finally {
    lock.releaseLock();
  }
}

function checkAndIncrementAiLimit_() {
  var props = PropertiesService.getScriptProperties();
  var limit = parseInt(props.getProperty('DAILY_AI_LIMIT') || '200', 10);
  var today = new Date().toISOString().slice(0, 10);
  var key = 'AI_COUNT_' + today;
  var cur = parseInt(props.getProperty(key) || '0', 10);
  if (cur >= limit) {
    throw new Error('Daily AI limit (' + limit + ') reached. Try again tomorrow.');
  }
  props.setProperty(key, String(cur + 1));
}

function callGeminiProxy_(body) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('GEMINI_API_KEY is not set in Script Properties.');
  var model = props.getProperty('GEMINI_MODEL') || 'gemini-helium';

  checkAndIncrementAiLimit_();

  var letters = ['A', 'B', 'C', 'D', 'E'];
  var opts = Array.isArray(body.opts) ? body.opts : [];
  var prompt =
    'SSC/IBPS प्रतियोगी परीक्षा प्रश्न का सटीक उत्तर बताओ और किरण पब्लिकेशन स्टाइल में 4-स्टेप हिंदी व्याख्या दो।\n' +
    'विषय: ' + (body.subject || 'English') + ' | अध्याय: ' + (body.chapter || '') + '\n' +
    'प्रश्न: ' + body.q + '\n' +
    'ऑप्शन:\n' + opts.map(function (o, i) { return letters[i] + ') ' + o; }).join('\n');

  var reqPayload = {
    model: model,
    store: false,
    system_instruction: 'You are an expert Indian SSC & IBPS teacher. Verify grammar/rules rigorously and output strict JSON only.',
    input: prompt,
    response_format: {
      type: 'text',
      mime_type: 'application/json',
      schema: {
        type: 'object',
        properties: {
          ans: { type: 'integer' },
          confidence: { type: 'string' },
          exp_hi: {
            type: 'object',
            properties: {
              step1: { type: 'string' },
              step2: { type: 'string' },
              step3: { type: 'string' },
              step4: { type: 'string' }
            },
            required: ['step1', 'step2', 'step3', 'step4']
          },
          exp_en: {
            type: 'object',
            properties: {
              step1: { type: 'string' },
              step2: { type: 'string' },
              step3: { type: 'string' },
              step4: { type: 'string' }
            },
            required: ['step1', 'step2', 'step3', 'step4']
          }
        },
        required: ['ans', 'exp_hi', 'exp_en']
      }
    }
  };

  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1/interactions', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify(reqPayload),
    muteHttpExceptions: true
  });

  var code = res.getResponseCode();
  var text = res.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error('Gemini HTTP ' + code + ': ' + text.slice(0, 220));
  }
  var data = JSON.parse(text);
  var outText = data.output_text || '';
  if (!outText && Array.isArray(data.steps)) {
    for (var i = data.steps.length - 1; i >= 0; i--) {
      var s = data.steps[i];
      if (s && s.type === 'model_output' && Array.isArray(s.content)) {
        outText = s.content.filter(function (c) { return c.type === 'text'; }).map(function (c) { return c.text; }).join('');
        if (outText) break;
      }
    }
  }
  outText = String(outText).replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '').trim();
  var parsed = JSON.parse(outText);
  if (typeof parsed.ans !== 'number' || parsed.ans < 0 || parsed.ans >= opts.length) {
    parsed.ans = Math.min(Math.max(0, parseInt(parsed.ans, 10) || 0), Math.max(0, opts.length - 1));
  }
  return parsed;
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'all';
    if (action === 'ping') {
      var props = PropertiesService.getScriptProperties();
      return jsonOut_({
        ok: true,
        count: Object.keys(readAllRows_()).length,
        aiReady: Boolean(props.getProperty('GEMINI_API_KEY'))
      });
    }
    var map = readAllRows_();
    return jsonOut_({ ok: true, count: Object.keys(map).length, answers: map });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = body.action || 'save';

    if (action === 'save') {
      if (!body.id) return jsonOut_({ ok: false, error: 'Missing id' });
      var saved = upsertRow_({
        id: body.id,
        chapter: body.chapter,
        q: body.q,
        ans: body.ans,
        ansText: body.ansText,
        exp_hi: body.exp_hi,
        exp: body.exp || body.exp_en,
        source: body.source || 'student'
      });
      return jsonOut_(saved);
    }

    if (action === 'ai_solve') {
      var existing = readAllRows_();
      if (body.id && existing[body.id] && typeof existing[body.id].ans === 'number' && existing[body.id].exp_hi && existing[body.id].exp_hi.step1) {
        return jsonOut_({ ok: true, cached: true, result: existing[body.id] });
      }
      var solved = callGeminiProxy_(body);
      if (body.id) {
        upsertRow_({
          id: body.id,
          chapter: body.chapter,
          q: body.q,
          ans: solved.ans,
          exp_hi: solved.exp_hi,
          exp: solved.exp_en,
          source: 'gemini-ai'
        });
      }
      return jsonOut_({ ok: true, cached: false, result: solved });
    }

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}
