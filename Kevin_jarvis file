// Kevin's Jarvis Bot - Telegram + Google Sheets + Gemini
// Talk or type. It answers questions, searches the web and sets reminders.
// Paste into: Google Sheet > Extensions > Apps Script. Fill the 4 PASTE_ lines (lines 5-8).

const TG_TOKEN = 'PASTE_TELEGRAM_TOKEN';
const GEMINI_KEY = 'PASTE_GEMINI_KEY';
const MODEL = 'PASTE_MODEL_ID'; // fast model (Flash-Lite): sorting your messages, reminders, nudges
const MODEL2 = 'PASTE_SECOND_MODEL_ID'; // smarter model (a Flash model): answers and search; also the backup
const NAME = 'Kevin';
const TZ = Session.getScriptTimeZone(); // set in Project Settings > Time zone

const HELP = 'Just talk or type to me. I can answer questions, search the web and remind you of things.\n\n' +
  'Commands:\n' +
  '/ask - ask me anything\n' +
  '/search - search the web\n' +
  '/remind - set a reminder\n' +
  '/tasks - show pending reminders\n' +
  '/help - this message';

// Run this ONCE: creates the sheet header and a timer that runs every minute.
function setup() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(1).create();
  const sh = sheet_();
  if (sh.getLastRow() === 0) sh.appendRow(['chat_id', 'task', 'why', 'due', 'nudge_at', 'sent']);
}

function tick() {
  readMessages_();
  sendNudges_();
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('tasks') || ss.insertSheet('tasks');
}

function tg_(method, payload) {
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + TG_TOKEN + '/' + method, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  return JSON.parse(r.getContentText());
}

function send_(chatId, text) {
  tg_('sendMessage', { chat_id: chatId, text: String(text).slice(0, 3900) });
}

// Ask Gemini. Tries one model and, if it fails (limit reached, error), tries the other.
// preferSmart = true tries MODEL2 first. audioB64 = optional voice note. useSearch = web search.
function ai_(prompt, asJson, audioB64, useSearch, preferSmart) {
  const order = preferSmart ? [MODEL2, MODEL] : [MODEL, MODEL2];
  let lastErr;
  for (const mdl of order) {
    try {
      return callGemini_(mdl, prompt, asJson, audioB64, useSearch);
    } catch (e) {
      lastErr = e;
    }
  }
  throw lastErr;
}

function callGemini_(model, prompt, asJson, audioB64, useSearch) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent';
  const parts = [{ text: prompt }];
  if (audioB64) parts.unshift({ inline_data: { mime_type: 'audio/ogg', data: audioB64 } });
  const body = { contents: [{ parts: parts }] };
  if (asJson) body.generationConfig = { responseMimeType: 'application/json' };
  if (useSearch) body.tools = [{ google_search: {} }];
  const r = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': GEMINI_KEY },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  const data = JSON.parse(r.getContentText());
  if (!data.candidates) throw new Error(r.getContentText());
  return data.candidates[0].content.parts.map(p => p.text || '').join('');
}

// Download a Telegram voice note and return it as base64.
function voiceB64_(voice) {
  const info = tg_('getFile', { file_id: voice.file_id });
  const r = UrlFetchApp.fetch('https://api.telegram.org/file/bot' + TG_TOKEN + '/' + info.result.file_path);
  return Utilities.base64Encode(r.getContent());
}

// 1) Read new Telegram messages (text or voice).
function readMessages_() {
  const props = PropertiesService.getScriptProperties();
  const offset = Number(props.getProperty('offset') || 0);
  const res = tg_('getUpdates', { offset: offset, timeout: 0 });
  (res.result || []).forEach(u => {
    props.setProperty('offset', String(u.update_id + 1));
    const m = u.message;
    if (!m || !(m.text || m.voice)) return;
    const chatId = m.chat.id;
    // Only the first person who sends /start can use the bot (protects your free quota).
    if (!props.getProperty('owner') && m.text === '/start') props.setProperty('owner', String(chatId));
    if (props.getProperty('owner') !== String(chatId)) return;
    try {
      handle_(chatId, m);
    } catch (e) {
      console.error(e); // see the real reason under Executions
      send_(chatId, 'Sorry, something went wrong. Please try again.');
    }
  });
}

function handle_(chatId, m) {
  if (m.voice) return route_(chatId, null, voiceB64_(m.voice), null);
  const cmd = m.text.match(/^\/(\w+)(?:@\w+)?\s*([\s\S]*)$/);
  if (!cmd) return route_(chatId, m.text, null, null);
  const name = cmd[1].toLowerCase();
  const arg = cmd[2].trim();
  if (name === 'start') return send_(chatId, 'Hi ' + NAME + '! I am your Jarvis.\n\n' + HELP);
  if (name === 'help') return send_(chatId, HELP);
  if (name === 'tasks') return tasks_(chatId);
  if (['ask', 'search', 'remind'].indexOf(name) < 0) return send_(chatId, 'I do not know that command. Send /help.');
  if (!arg) return send_(chatId, 'Add your words after the command, for example: /' + name + ' ...');
  if (name === 'ask') return answer_(chatId, arg, false);
  if (name === 'search') return answer_(chatId, arg, true);
  return route_(chatId, arg, null, 'reminder');
}

// The AI decides: is this a reminder, a question, or something that needs a web search?
function route_(chatId, text, audioB64, forced) {
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  const said = audioB64 ? 'The user sent the attached voice message.' : 'The user says: ' + JSON.stringify(text) + '.';
  const out = JSON.parse(ai_(
    'Now is ' + now + ' (' + TZ + '). ' + said + (forced ? ' The user wants a reminder.' : '') + ' ' +
    'Return JSON only: {"heard": what the user said, word for word, ' +
    '"intent": "reminder" if they want to remember or be reminded of something, ' +
    '"search" if the answer needs live or recent facts (news, prices, weather, scores, latest), otherwise "question", ' +
    '"task": short task or null, "why": purpose in one short line or null, ' +
    '"due": "yyyy-MM-dd HH:mm" in local time or null (for a reminder with no time given, pick the next sensible time), ' +
    '"prep_minutes": integer 5 to 60 or null}.', true, audioB64, false));
  if (forced) out.intent = forced;
  if (out.intent === 'reminder') return saveReminder_(chatId, out);
  answer_(chatId, out.heard || text, out.intent === 'search');
}

// Nudge time = due time - prep time.
function saveReminder_(chatId, out) {
  const due = out.due ? Utilities.parseDate(out.due, TZ, 'yyyy-MM-dd HH:mm') : new Date(Date.now() + 3600000);
  const prep = Number(out.prep_minutes) || 10;
  const nudgeAt = new Date(due.getTime() - prep * 60000);
  sheet_().appendRow([chatId, out.task || out.heard, out.why || '', due, nudgeAt, '']);
  send_(chatId, 'Got it: "' + out.heard + '". I will nudge you at ' + Utilities.formatDate(nudgeAt, TZ, 'EEE d MMM, HH:mm') + '.');
}

// Answer a question. With useSearch it tries live Google Search first.
function answer_(chatId, question, useSearch) {
  const persona = 'You are Jarvis, ' + NAME + "'s smart, friendly personal assistant. " +
    'Answer clearly and briefly (under 150 words) unless more detail is asked. If you are not sure, say so. ' +
    'Question: ' + question;
  let text;
  try {
    text = ai_(persona, false, null, useSearch, true);
  } catch (e) {
    if (!useSearch) throw e;
    console.error(e);
    text = ai_(persona, false, null, false, true) +
      '\n\n(Live web search is not available right now, so this comes from my own knowledge and may be out of date.)';
  }
  send_(chatId, text);
}

function tasks_(chatId) {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const mine = rows.filter(r => String(r[0]) === String(chatId) && !r[5]);
  if (!mine.length) return send_(chatId, 'No pending reminders.');
  send_(chatId, 'Pending:\n' + mine.map(r =>
    '- ' + r[1] + ' (' + Utilities.formatDate(new Date(r[3]), TZ, 'EEE d MMM, HH:mm') + ')').join('\n'));
}

// 2) Send a caring, mentor-style nudge when it is time.
function sendNudges_() {
  const sh = sheet_();
  const rows = sh.getDataRange().getValues();
  const now = new Date();
  for (let i = 1; i < rows.length; i++) {
    const [chatId, task, why, due, nudgeAt, sent] = rows[i];
    if (sent || !nudgeAt || new Date(nudgeAt) > now) continue;
    const mins = Math.max(0, Math.round((new Date(due) - now) / 60000));
    let msg;
    try {
      msg = ai_('You are ' + NAME + "'s caring mentor, like a loving parent. " +
        'Write a short nudge (max 2 sentences) addressed to ' + NAME + '. ' +
        'Task: ' + task + '. Why it matters: ' + why + '. Minutes left: ' + mins + '.', false, null, false);
    } catch (e) {
      msg = NAME + ', reminder: ' + task + ' (' + mins + ' min left).';
    }
    send_(chatId, msg);
    sh.getRange(i + 1, 6).setValue('yes');
  }
}
