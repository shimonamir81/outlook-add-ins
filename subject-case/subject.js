/*
 * Subject Case - Outlook add-in.
 * Capitalizes the words in the subject of NEW emails, except connecting words (a, for, to, and...).
 *   1. While writing: once body text starts changing, the subject is fixed, and checking stops.
 *   2. On Send: safety net. It never blocks or delays an email for more than a few seconds.
 *   3. "Fix subject" button.
 * Replies and forwards are never changed. The body is only measured (its length), never kept or written.
 * Runs entirely inside Outlook. No email content is stored or sent anywhere.
 */
var VERSION = "1.0";
var SETTINGS_NAME = "subjectCase";
var CHECK_EVERY = 1000;          // ms between the end of one check and the start of the next
var CHECK_FOR = 270000;          // stop after 4.5 minutes (Outlook ends the add-in after about 5)
var SEND_LIMIT = 4000;           // Send continues after this, whatever happens
var DEFAULTS = {
  onSend: true,
  onBody: true,
  small: "a, an, the, and, but, or, nor, as, at, by, for, from, in, into, of, on, onto, per, to, via, vs, with",
  special: "ICL, SAP, BFC, IFRS, GAAP, ERP, EBITDA, P&L, KPI, FX, VAT, HR, CFO, CEO, PDF, FYI, ASAP"
};
var CONFIG = { onSend: DEFAULTS.onSend, onBody: DEFAULTS.onBody, small: DEFAULTS.small, special: DEFAULTS.special };

// ------------------------------------------------------------------ settings (written only by the settings pane)
function loadConfig() {
  try {
    var s = Office.context.roamingSettings.get(SETTINGS_NAME);
    if (!s) return;
    ["onSend", "onBody"].forEach(function (k) { if (typeof s[k] === "boolean") CONFIG[k] = s[k]; });
    ["small", "special"].forEach(function (k) { if (typeof s[k] === "string") CONFIG[k] = s[k]; });
  } catch (e) { /* defaults */ }
}
function storeConfig(done) {
  var rs = Office.context.roamingSettings;
  rs.set(SETTINGS_NAME, { onSend: CONFIG.onSend, onBody: CONFIG.onBody, small: CONFIG.small, special: CONFIG.special });
  rs.saveAsync(done);
}
function listOf(text) { return String(text || "").split(/[,;\n]+/).map(function (w) { return w.trim(); }).filter(Boolean); }

// ------------------------------------------------------------------ the rules
var LETTER = "A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u024F";
var ANY_LETTER = new RegExp("[" + LETTER + "0-9\u0590-\u05FF\u0600-\u06FF]");
var EDGES = new RegExp("^([^" + LETTER + "0-9\u0590-\u05FF]*)([\\s\\S]*?)([^" + LETTER + "0-9\u0590-\u05FF]*)$");
var FIRST_LETTER = new RegExp("^[" + LETTER + "]");

function titleCase(subject, cfg) {
  cfg = cfg || CONFIG;
  var small = {}, special = {};
  listOf(cfg.small).forEach(function (w) { small["_" + w.toLowerCase()] = true; });
  listOf(cfg.special).forEach(function (w) { special["_" + w.toLowerCase()] = w; });

  var tok = String(subject).split(/(\s+)/), words = [];
  for (var i = 0; i < tok.length; i += 2) if (ANY_LETTER.test(tok[i])) words.push(i);
  if (!words.length) return subject;
  var last = words[words.length - 1], start = true;       // start = first word of the subject or of a new part

  for (var k = 0; k < tok.length; k += 2) {
    var t = tok[k];
    if (!t) continue;
    if (!ANY_LETTER.test(t)) { if (/^[-\u2013\u2014|:]+$/.test(t)) start = true; continue; }
    tok[k] = oneToken(t, start, k === last);
    start = /[:?!|][)\]"'\u201D\u2019]*$/.test(t);
  }
  var out = tok.join("");
  return out.length === subject.length ? out : subject;

  function oneToken(t, isStart, isLast) {
    if (t !== t.toLowerCase()) return t;                    // has capitals already: ICL, iPhone, Q3
    if (/@|:\/\/|^www\.|\\|_/.test(t) || /[a-z0-9]\.[a-z0-9]/.test(t)) return t;   // address, link, path, file name
    var e = EDGES.exec(t), core = e[2];
    if (special["_" + core]) return e[1] + special["_" + core] + e[3];
    var parts = core.split(/([-\u2010\u2011\u2013\/])/);
    for (var p = 0; p < parts.length; p += 2) {
      var w = parts[p];
      if (special["_" + w]) { parts[p] = special["_" + w]; continue; }
      if (!FIRST_LETTER.test(w)) continue;                  // Hebrew, or starts with a digit (2nd, 10am)
      if (small["_" + w] && !(isStart && p === 0) && !(isLast && p === parts.length - 1)) continue;
      parts[p] = w.charAt(0).toUpperCase() + w.slice(1);
    }
    return e[1] + parts.join("") + e[3];
  }
}

// RE: / FW: and the Hebrew equivalents. A second guard for reopened drafts of replies and forwards.
var PREFIX_RE = /^[\s\u200E\u200F]*(?:re|fw|fwd|\u05D4\u05E9\u05D1|\u05EA\u05E9\u05D5\u05D1\u05D4|\u05D4\u05E2\u05D1\u05E8\u05D4|\u05D4\u05D5\u05E2\u05D1\u05E8)\s*(?:\[\d+\])?\s*:/i;

// ------------------------------------------------------------------ Outlook
function good(r) { return !!r && r.status === Office.AsyncResultStatus.Succeeded; }

function isNewEmail(item, cb) {
  if (item.inReplyTo) return cb(false);
  if (!item.getComposeTypeAsync) return cb(true);
  item.getComposeTypeAsync(function (r) {
    var type = good(r) && r.value && r.value.composeType;
    cb(!type || type === "newMail");
  });
}
/** done(code): changed, same, empty, reply, failed */
function fixSubject(item, done) {
  item.subject.getAsync(function (r) {
    if (!good(r)) return done("failed");
    var before = r.value || "";
    if (!before.trim()) return done("empty");
    if (PREFIX_RE.test(before)) return done("reply");
    var after = titleCase(before);
    if (after === before) return done("same");
    item.subject.setAsync(after, function (w) { done(good(w) ? "changed" : "failed"); });
  });
}

/**
 * Waits until the user is writing the body: the subject is filled in and unchanged since the last check,
 * while the length of the body text has changed. One check at a time; only a number and the subject are held.
 */
var stopWatching = null;
function watch(item, done) {
  var began = Date.now(), timer = null, over = false, lastLength = -1, lastSubject = null;
  function stop() {
    if (over) return;
    over = true;
    clearTimeout(timer);
    if (stopWatching === stop) stopWatching = null;
    item = null; lastSubject = null;
    done();
  }
  function next() {
    if (over) return;
    if (Date.now() - began >= CHECK_FOR) return stop();
    timer = setTimeout(check, CHECK_EVERY);
  }
  function check() {
    if (over) return;
    try {
      item.body.getAsync(Office.CoercionType.Text, function (b) {
        if (over) return;
        if (!good(b)) return next();
        var length = String(b.value || "").replace(/\s+/g, "").length;
        item.subject.getAsync(function (s) {
          if (over) return;
          if (!good(s)) return next();
          var subject = s.value || "";
          var inBody = lastLength >= 0 && length !== lastLength && length > 0 && subject.trim() && subject === lastSubject;
          lastLength = length; lastSubject = subject;
          if (inBody) return fixSubject(item, stop);
          next();
        });
      });
    } catch (e) { stop(); }
  }
  if (stopWatching) stopWatching();
  stopWatching = stop;
  check();
  // Hard stop, even if Outlook never answers a check.
  var guard = setTimeout(stop, CHECK_FOR + 5000), finish = done;
  done = function () { clearTimeout(guard); finish(); };
}

function onNewMessage(event) {
  var end = function () { event.completed(); };
  try {
    loadConfig();
    if (!CONFIG.onBody) return end();
    var item = Office.context.mailbox.item;
    isNewEmail(item, function (yes) { if (yes) watch(item, end); else end(); });
  } catch (e) { end(); }
}

function onMessageSend(event) {
  var over = false, timer = null;
  var finish = function () { if (!over) { over = true; clearTimeout(timer); event.completed({ allowEvent: true }); } };
  try {
    if (stopWatching) stopWatching();
    loadConfig();
    if (!CONFIG.onSend) return finish();
    timer = setTimeout(finish, SEND_LIMIT);
    var item = Office.context.mailbox.item;
    isNewEmail(item, function (yes) { if (yes && !over) fixSubject(item, finish); else finish(); });
  } catch (e) { finish(); }
}

var SAY = {
  changed: "Subject fixed.",
  same: "The subject already follows your rules.",
  empty: "Write a subject first, then click Fix subject.",
  reply: "Replies and forwards keep their subject, so nothing was changed.",
  failed: "Outlook didn't accept the change. Click inside the email body and try again."
};
function fixSubjectButton(event) {
  var over = false, end = function () { if (!over) { over = true; event.completed(); } };
  var say = function (code) {
    var T = Office.MailboxEnums.ItemNotificationMessageType, bad = code === "failed";
    var m = { message: SAY[code], type: bad ? T.ErrorMessage : T.InformationalMessage };
    if (!bad) { m.icon = "Icon.16"; m.persistent = false; }
    try { Office.context.mailbox.item.notificationMessages.replaceAsync("subjectCase", m, end); } catch (e) { end(); }
  };
  try {
    loadConfig();
    var item = Office.context.mailbox.item;
    isNewEmail(item, function (yes) { if (yes) fixSubject(item, say); else say("reply"); });
  } catch (e) { say("failed"); }
}

if (typeof Office !== "undefined") {
  if (Office.onReady) Office.onReady(function () {});
  try {
    Office.actions.associate("onNewMessage", onNewMessage);
    Office.actions.associate("onMessageSend", onMessageSend);
    Office.actions.associate("fixSubjectButton", fixSubjectButton);
  } catch (e) { /* settings pane */ }
}
if (typeof module !== "undefined" && module.exports) {
  module.exports = { titleCase: titleCase, onNewMessage: onNewMessage, onMessageSend: onMessageSend, fixSubjectButton: fixSubjectButton, SAY: SAY };
}
