/**
 * NULL NARRATE — backend (Google Apps Script)
 * Saves narration uploads straight into your Google Drive, counts them,
 * and closes each script after MAX_PER_SCRIPT recordings so the next one opens.
 *
 * Drive layout (made by setup()):
 *   Null Narrate/
 *     Scripts/        <- one Google Doc per script, named "W01-02 Title"
 *     Submissions/    <- one folder per script code, the audio files land here
 *     Writing/Short, Writing/Long  <- each writing submission saved as a Google Doc
 *     Null Narrate log  (Google Sheet: narration tab + Writing tab, with credits)
 */

const MAX_PER_SCRIPT = 4;   // recordings before a script closes (set 3 if you prefer)
const MAX_MB = 35;          // biggest file accepted (Apps Script limit is about 50 MB incl. encoding)
const NOTIFY_ME = true;     // email you on every new recording
const AUDIO_EXT = ['wav', 'mp3', 'm4a', 'aiff', 'aif', 'flac', 'ogg'];
const WORDS = { short: 250, long: 1000 }; // writing limits (keep the same as in index.html)

/* ---------- run this once from the editor ---------- */
function setup() {
  // uses an existing "Null Narrate" folder (and its Scripts folder) if you already have one
  const found = DriveApp.getFoldersByName('Null Narrate');
  const root = found.hasNext() ? found.next() : DriveApp.createFolder('Null Narrate');
  const scripts = child_(root, 'Scripts');
  const subs = child_(root, 'Submissions');
  child_(child_(root, 'Writing'), 'Short');
  child_(child_(root, 'Writing'), 'Long');

  const log = SpreadsheetApp.create('Null Narrate log');
  log.getSheets()[0].setName('Narration').appendRow(['Time', 'Code', 'Script', 'Name', 'Email', 'TikTok', 'Instagram', 'Other link', 'Note', 'File']);
  DriveApp.getFileById(log.getId()).moveTo(root);

  PropertiesService.getScriptProperties().setProperties({
    SCRIPTS: scripts.getId(), SUBS: subs.getId(), LOG: log.getId()
  });
  Logger.log('Ready. Your folder: ' + root.getUrl());
}

/* ---------- page asks for the current state ---------- */
function doGet() {
  return json_(state_());
}

/* ---------- page sends a recording ---------- */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  if (d.website) return json_({ ok: true }); // honeypot field, filled only by bots
  if (d.type === 'writing') return writing_(d);

  const name = clean_(d.name, 80), email = clean_(d.email, 120);
  if (!name || !/^\S+@\S+\.\S+$/.test(email) || !d.file || !d.code) {
    return json_({ ok: false, error: 'Please add your name, a valid email and an audio file.' });
  }
  const ext = String(d.filename || '').split('.').pop().toLowerCase();
  if (AUDIO_EXT.indexOf(ext) < 0) return json_({ ok: false, error: 'Please send WAV, MP3, M4A, AIFF, FLAC or OGG.' });
  if (d.file.length * 0.75 > MAX_MB * 1024 * 1024) return json_({ ok: false, error: 'File is over ' + MAX_MB + ' MB. Try a shorter take or MP3.' });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let saved, open;
  try {
    open = openScript_();
    if (!open || open.code !== d.code) {
      lock.releaseLock();
      return json_({ ok: false, error: 'That script just filled up. The next one is open now.', state: state_() });
    }
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
    const fname = open.code + ' - ' + name.replace(/[^\p{L}\p{N} _-]/gu, '').slice(0, 40) + ' - ' + stamp + '.' + ext;
    const blob = Utilities.newBlob(Utilities.base64Decode(d.file), d.mime || 'audio/' + ext, fname);
    saved = subFolder_(open.code, true).createFile(blob);
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }

  const p = PropertiesService.getScriptProperties().getProperties();
  SpreadsheetApp.openById(p.LOG).getSheets()[0].appendRow([
    new Date(), open.code, open.title, name, email,
    clean_(d.tiktok, 80), clean_(d.instagram, 80), clean_(d.other, 200), clean_(d.note, 500), saved.getUrl()
  ]);
  if (NOTIFY_ME) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'New narration: ' + open.code + ' by ' + name,
      open.title + '\n' + name + ' <' + email + '>\n' + saved.getUrl());
  }
  return json_({ ok: true, state: state_() });
}

/* ---------- writing submissions ---------- */
function writing_(d) {
  const name = clean_(d.name, 80), email = clean_(d.email, 120), title = clean_(d.title, 150);
  const text = String(d.text || '').trim(), len = d.length === 'long' ? 'long' : 'short';
  const n = (text.match(/\S+/g) || []).length;
  if (!name || !/^\S+@\S+\.\S+$/.test(email) || !title || !n) return json_({ ok: false, error: 'Please add a title, your text, your name and a valid email.' });
  if (n > WORDS[len]) return json_({ ok: false, error: 'That piece is ' + n + ' words. The ' + len + ' limit is ' + WORDS[len] + '.' });

  const root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('SCRIPTS')).getParents().next();
  const folder = child_(child_(root, 'Writing'), len === 'long' ? 'Long' : 'Short');
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
  const doc = DocumentApp.create(stamp + ' - ' + title + ' - ' + name);
  const body = doc.getBody();
  body.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph(name + ' · ' + email + ' · ' + n + ' words (' + len + ')' +
    [d.tiktok, d.instagram, d.other].map(x => clean_(x, 200)).filter(String).map(x => ' · ' + x).join(''));
  text.split(/\n+/).forEach(p => body.appendParagraph(p));
  body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH && body.getChild(0).asParagraph().getText() === '' && body.removeChild(body.getChild(0));
  doc.saveAndClose();
  const file = DriveApp.getFileById(doc.getId());
  file.moveTo(folder);

  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('LOG'));
  let sh = ss.getSheetByName('Writing');
  if (!sh) { sh = ss.insertSheet('Writing'); sh.appendRow(['Time', 'Length', 'Words', 'Title', 'Name', 'Email', 'TikTok', 'Instagram', 'Other link', 'Doc']); }
  sh.appendRow([new Date(), len, n, title, name, email, clean_(d.tiktok, 80), clean_(d.instagram, 80), clean_(d.other, 200), file.getUrl()]);
  if (NOTIFY_ME) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'New writing (' + len + '): ' + title + ' by ' + name, file.getUrl());
  }
  return json_({ ok: true });
}

function child_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* ---------- helpers ---------- */
function scripts_() {
  const p = PropertiesService.getScriptProperties().getProperties();
  const it = DriveApp.getFolderById(p.SCRIPTS).getFilesByType(MimeType.GOOGLE_DOCS);
  const out = [];
  while (it.hasNext()) {
    const f = it.next(), n = f.getName().trim();
    const m = n.match(/^(\S+)\s+(.*)$/);
    out.push({ id: f.getId(), code: m ? m[1] : n, title: m ? m[2].replace(/^[-–—:\s]+/, '') : n });
  }
  out.sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
  return out;
}

function subFolder_(code, create) {
  const subs = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('SUBS'));
  const it = subs.getFoldersByName(code);
  if (it.hasNext()) return it.next();
  return create ? subs.createFolder(code) : null;
}

function count_(code) {
  const f = subFolder_(code, false);
  if (!f) return 0;
  let n = 0;
  const it = f.getFiles();
  while (it.hasNext()) { it.next(); n++; }
  return n;
}

function openScript_() {
  const list = scripts_();
  for (let i = 0; i < list.length; i++) {
    if (count_(list[i].code) < MAX_PER_SCRIPT) return list[i];
  }
  return null;
}

function state_() {
  const list = scripts_();
  let open = null;
  const upcoming = [], closed = [];
  list.forEach(s => {
    const c = count_(s.code);
    if (c >= MAX_PER_SCRIPT) closed.push({ code: s.code, title: s.title });
    else if (!open) open = { code: s.code, title: s.title, count: c, text: DocumentApp.openById(s.id).getBody().getText() };
    else upcoming.push({ code: s.code, title: s.title });
  });
  return { max: MAX_PER_SCRIPT, maxMb: MAX_MB, open: open, upcoming: upcoming.slice(0, 5), closed: closed.reverse().slice(0, 6) };
}

function clean_(v, n) { return String(v || '').trim().slice(0, n); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
