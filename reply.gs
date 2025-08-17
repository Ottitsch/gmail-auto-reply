/***** CONFIG *****/
const GEMINI_MODEL = 'gemini-1.5-flash-latest';
const LOOKBACK_DAYS = 1;
const MAX_THREADS_PER_RUN = 20;
const PROCESSED_LABEL_NAME = 'auto-drafted/gemini';
const SUBJECT_PREFIX = 'INSERT TRIGGER SUBJECT LINE HERE';

/***** MAIN *****/
function checkUnansweredAndDraft() {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('Missing GEMINI_API_KEY in Script Properties.');

  const processedLabel = getOrCreateLabel_(PROCESSED_LABEL_NAME);

  const query = `in:inbox -in:chats newer_than:${LOOKBACK_DAYS}d subject:"${SUBJECT_PREFIX}"`;
  const threads = GmailApp.search(query, 0, MAX_THREADS_PER_RUN);

  const myAddresses = [Session.getActiveUser().getEmail(), ...GmailApp.getAliases()]
    .filter(Boolean).map(s => s.toLowerCase());

  threads.forEach(thread => {
    if (thread.getLabels().some(l => l.getName() === PROCESSED_LABEL_NAME)) return;

    const messages = thread.getMessages();
    const last = messages[messages.length - 1];
    const from = (last.getFrom() || '').toLowerCase();
    if (myAddresses.some(a => from.includes(a))) return;
    if (/no[-\s]?reply|mailer-daemon|postmaster/i.test(from)) return;

    const rawSubject = thread.getFirstMessageSubject() || '';
    const normalized = normalizeSubject_(rawSubject);
    if (!normalized.startsWith(SUBJECT_PREFIX)) return;

    const body = (last.getPlainBody() || last.getBody().replace(/<[^>]+>/g, ' '))
      .replace(/\s+\n/g, '\n').trim()
      .slice(0, 4000);

    const prompt = [
      'Draft a helpful, professional reply to the email below.',
      'Requirements:',
      '- Use the SAME language as the sender.',
      '- Be concise and friendly; ask at most one clarifying question if needed.',
      "- Do NOT invent facts or include a signature block; end with a simple sign-off (e.g., 'Best regards,').",
      '',
      `Subject: ${rawSubject}`,
      `From: ${from}`,
      '',
      '--- ORIGINAL EMAIL ---',
      body
    ].join('\n');

    const replyText = callGemini_(prompt, apiKey);
    thread.createDraftReply(replyText);
    processedLabel.addToThread(thread);
    Utilities.sleep(300);
  });
}

/***** GEMINI CALL *****/
function callGemini_(prompt, apiKey) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${apiKey}`;
  const payload = {
    contents: [
      {
        parts: [
          { text: prompt }
        ]
      }
    ]
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const data = JSON.parse(res.getContentText() || '{}');
  if (code >= 400) {
    const msg = (data.error && data.error.message) || res.getContentText();
    throw new Error(`Gemini API error ${code}: ${msg}`);
  }
  // Grab the first text candidate
  return (data.candidates && data.candidates[0].content.parts[0].text || '').trim();
}

/***** HELPERS *****/
function normalizeSubject_(s) {
  let prev;
  do {
    prev = s;
    s = s.replace(/^\s*(re|aw|wg|fwd|fw|antwort|weiterleitung)\s*:\s*/i, '');
  } while (s !== prev);
  return s.trim();
}

function getOrCreateLabel_(name) {
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
}

/***** ONE-TIME SETUP *****/
function setup() {
  getOrCreateLabel_(PROCESSED_LABEL_NAME);
  ScriptApp.newTrigger('checkUnansweredAndDraft')
    .timeBased()
    .everyHours(1)
    .create();
  Logger.log('Setup complete: label & hourly trigger ready.');
}
