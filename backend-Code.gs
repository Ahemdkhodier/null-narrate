/**
 * NULL NARRATE — backend (Google Apps Script)
 * Saves narration uploads straight into your Google Drive, counts them,
 * and closes each script after MAX_PER_SCRIPT recordings. Narrators can pick any open script.
 *
 * Drive layout (made by setup()):
 *   Null Narrate/
 *     Scripts/        <- one Google Doc per script, named "W01-02 Title"
 *     Submissions/    <- one folder per script code, the audio files land here
 *     Writing/         <- each writing submission saved as a Google Doc
 *     Null Narrate log  (Google Sheet: narration tab + Writing tab, with credits)
 */

const MAX_PER_SCRIPT = 4;   // recordings before a script closes (set 3 if you prefer)
const MAX_MB = 35;          // biggest file accepted (Apps Script limit is about 50 MB incl. encoding)
const NOTIFY_ME = true;     // send an email on every new recording or piece of writing
const NOTIFY_TO = 'hinullzine@gmail.com'; // where those emails go
const AUDIO_EXT = ['wav', 'mp3', 'm4a', 'aiff', 'aif', 'flac', 'ogg'];
const MAX_WORDS = 20000;    // safety cap only, so nobody can paste a whole book to break a Doc

// spam protection: how many submissions the whole site accepts per hour,
// and how many pieces of writing one email address can send per day
const AUDIO_PER_HOUR = 40;
const WRITING_PER_HOUR = 30;
const WRITING_PER_EMAIL_PER_DAY = 3;

/* ---------- run this once from the editor ---------- */
function setup() {
  // uses an existing "Null Narrate" folder (and its Scripts folder) if you already have one
  const found = DriveApp.getFoldersByName('Null Narrate');
  const root = found.hasNext() ? found.next() : DriveApp.createFolder('Null Narrate');
  const scripts = child_(root, 'Scripts');
  const subs = child_(root, 'Submissions');
  child_(root, 'Writing');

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

  if (tooMany_('audio', AUDIO_PER_HOUR, 3600)) return json_({ ok: false, error: 'Lots of uploads right now. Please try again in an hour.' });
  const bytes = Utilities.base64Decode(d.file);
  if (!isAudio_(bytes)) return json_({ ok: false, error: 'That file does not look like an audio file.' });

  const p0 = PropertiesService.getScriptProperties().getProperties();
  const sent = SpreadsheetApp.openById(p0.LOG).getSheets()[0].getDataRange().getValues()
    .some(r => r[1] === d.code && String(r[4]).toLowerCase() === email.toLowerCase());
  if (sent) return json_({ ok: false, error: 'You already sent a recording for this script. Pick another open script.' });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let saved, open;
  try {
    open = scripts_().filter(s => s.code === d.code)[0];
    if (!open || count_(open.code) >= MAX_PER_SCRIPT) {
      lock.releaseLock();
      return json_({ ok: false, error: 'That script just filled up. Please choose another open script.', state: state_() });
    }
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
    const fname = open.code + ' - ' + name.replace(/[^\p{L}\p{N} _-]/gu, '').slice(0, 40) + ' - ' + stamp + '.' + ext;
    const blob = Utilities.newBlob(bytes, d.mime || 'audio/' + ext, fname);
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
    MailApp.sendEmail(NOTIFY_TO,
      'New narration: ' + open.code + ' by ' + name,
      open.title + '\n' + name + ' <' + email + '>\n' + saved.getUrl());
  }
  return json_({ ok: true, state: state_() });
}

/* ---------- writing submissions ---------- */
function writing_(d) {
  const name = clean_(d.name, 80), email = clean_(d.email, 120), title = clean_(d.title, 150);
  const text = String(d.text || '').trim();
  const n = (text.match(/\S+/g) || []).length;
  if (!name || !/^\S+@\S+\.\S+$/.test(email) || !title || !n) return json_({ ok: false, error: 'Please add a title, your text, your name and a valid email.' });
  if (n > MAX_WORDS) return json_({ ok: false, error: 'That piece is ' + n + ' words. Please send pieces under ' + MAX_WORDS + ' words.' });
  if (tooMany_('writing', WRITING_PER_HOUR, 3600)) return json_({ ok: false, error: 'Lots of submissions right now. Please try again in an hour.' });
  if (tooMany_('w:' + email.toLowerCase(), WRITING_PER_EMAIL_PER_DAY, 21600)) return json_({ ok: false, error: 'You have sent several pieces today. Please send the next one tomorrow.' });

  const root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('SCRIPTS')).getParents().next();
  const folder = child_(root, 'Writing');
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
  const doc = DocumentApp.create(stamp + ' - ' + title + ' - ' + name);
  const body = doc.getBody();
  body.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph(name + ' · ' + email + ' · ' + n + ' words' +
    [d.tiktok, d.instagram, d.other].map(x => clean_(x, 200)).filter(String).map(x => ' · ' + x).join(''));
  text.split(/\n+/).forEach(p => body.appendParagraph(p));
  body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH && body.getChild(0).asParagraph().getText() === '' && body.removeChild(body.getChild(0));
  doc.saveAndClose();
  const file = DriveApp.getFileById(doc.getId());
  file.moveTo(folder);

  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('LOG'));
  let sh = ss.getSheetByName('Writing');
  if (!sh) { sh = ss.insertSheet('Writing'); sh.appendRow(['Time', 'Length', 'Words', 'Title', 'Name', 'Email', 'TikTok', 'Instagram', 'Other link', 'Doc']); }
  sh.appendRow([new Date(), '', n, title, name, email, clean_(d.tiktok, 80), clean_(d.instagram, 80), clean_(d.other, 200), file.getUrl()]);
  if (NOTIFY_ME) {
    MailApp.sendEmail(NOTIFY_TO, 'New writing: ' + title + ' by ' + name, n + ' words\n' + file.getUrl());
  }
  return json_({ ok: true });
}

/* ---------- spam protection ---------- */
function tooMany_(key, max, seconds) {
  const c = CacheService.getScriptCache();
  const k = 'rl:' + key.slice(0, 200);
  const n = Number(c.get(k) || 0);
  if (n >= max) return true;
  c.put(k, String(n + 1), seconds);
  return false;
}

// checks the first bytes of the file, so renamed non-audio files are refused
function isAudio_(b) {
  const u = i => b[i] & 255, s = (i, n) => String.fromCharCode.apply(null, b.slice(i, i + n).map(x => x & 255));
  if (b.length < 12) return false;
  return (s(0, 4) === 'RIFF' && s(8, 4) === 'WAVE') || (s(0, 4) === 'FORM' && /AIF[FC]/.test(s(8, 4))) ||
    s(0, 4) === 'fLaC' || s(0, 4) === 'OggS' || s(0, 3) === 'ID3' || s(4, 4) === 'ftyp' ||
    (u(0) === 255 && (u(1) & 224) === 224);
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

function state_() {
  const open = [], closed = [];
  scripts_().forEach(s => {
    const c = count_(s.code);
    if (c >= MAX_PER_SCRIPT) closed.push({ code: s.code, title: s.title });
    else if (open.length < 12) open.push({ code: s.code, title: s.title, count: c, text: DocumentApp.openById(s.id).getBody().getText() });
  });
  return { max: MAX_PER_SCRIPT, maxMb: MAX_MB, scripts: open, closed: closed.reverse().slice(0, 6) };
}

function clean_(v, n) { return String(v || '').trim().slice(0, n); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
