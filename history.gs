/***** CONFIG *****/
const LOOKBACK_DAYS = 1;
const HISTORY_LOOKBACK_DAYS = 365; // how far back to collect history
const MAX_THREADS_PER_RUN = 20;
const PROCESSED_LABEL_NAME = 'auto-drafted/preview';
const SUBJECT_PREFIX = 'Wir haben diese Nachricht von '; // e.g. 'You have Received a Message from '

const MAX_BODY_CHARS = 4000;
const MAX_HISTORY_CHARS = 12000;
const NEWLINE = '\n';

/***** MAIN *****/
function checkUnansweredAndDraft() {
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
    if (myAddresses.some(a => from.includes(a))) return; // skip if last sender is me
    if (/no[-\s]?reply|mailer-daemon|postmaster/i.test(from)) return;

    const rawSubject = thread.getFirstMessageSubject() || '';
    const normalized = normalizeSubject_(rawSubject);
    if (!normalized.startsWith(SUBJECT_PREFIX)) return;

    // Figure out "X" in "You have Received a Message from X"
    const counterparty = normalized.slice(SUBJECT_PREFIX.length).trim();
    if (!counterparty) return;

    // Build conversation history across ALL threads that match this counterparty
    const history = buildHistoryForCounterparty_(counterparty, myAddresses);

    // Use the latest message body as the immediate email to answer
    const body = cleanBody_(last).slice(0, MAX_BODY_CHARS);

    const output = [
      `=== SUBJECT: ${rawSubject} ===`,
      `From: ${from}`,
      '',
      '--- CONVERSATION HISTORY WITH THIS SENDER (most recent last) ---',
      history,
      '',
      '--- MOST RECENT EMAIL TO REPLY TO ---',
      body,
      '============================================================='
    ].join(NEWLINE);

    Logger.log(output); // just print instead of sending to model
    processedLabel.addToThread(thread);
    Utilities.sleep(200);
  });
}

/***** HISTORY GATHERING *****/
function buildHistoryForCounterparty_(counterparty, myAddresses) {
  const subjectExact = `${SUBJECT_PREFIX}${counterparty}`;
  const q = [
    `-in:chats`,
    `newer_than:${HISTORY_LOOKBACK_DAYS}d`,
    `subject:"${subjectExact}"`
  ].join(' ');
  const threads = GmailApp.search(q, 0, 200);

  const items = [];
  threads.forEach(t => {
    t.getMessages().forEach(m => {
      const from = (m.getFrom() || '').toLowerCase();
      if (/no[-\s]?reply|mailer-daemon|postmaster/i.test(from)) return;
      const body = cleanBody_(m);
      items.push({
        ts: m.getDate().getTime(),
        from,
        isMe: myAddresses.some(a => from.includes(a)),
        body: body.slice(0, MAX_BODY_CHARS)
      });
    });
  });

  items.sort((a, b) => a.ts - b.ts);

  let budget = MAX_HISTORY_CHARS;
  const lines = [];
  for (const x of items) {
    const stamp = new Date(x.ts).toISOString();
    const who = x.isMe ? 'Me' : x.from;
    const chunk = `[${stamp}] ${who}:${NEWLINE}${x.body}${NEWLINE}${NEWLINE}`;
    if (budget - chunk.length < 0) break;
    lines.push(chunk);
    budget -= chunk.length;
  }
  return lines.join('').trim() || '(no prior history found in the last ' + HISTORY_LOOKBACK_DAYS + ' days)';
}

/***** HELPERS *****/
function cleanBody_(message) {
  const txt = message.getPlainBody() || message.getBody().replace(/<[^>]+>/g, ' ');
  return txt.replace(/\s+\n/g, '\n').replace(/[ \t]+/g, ' ').trim();
}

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
