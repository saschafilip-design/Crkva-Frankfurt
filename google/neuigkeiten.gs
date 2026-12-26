/**
 * Neuigkeiten der Gemeinde: nimmt Einträge aus formular.html an, legt sie in diese Tabelle,
 * schickt eine E-Mail zur Freigabe und gibt der App nur freigegebene Veranstaltungen heraus.
 *
 * Einrichten (einmal, am Computer, im Google-Konto der Kirchen-App):
 *  1. Neue Google-Tabelle anlegen, dann Erweiterungen > Apps Script, diesen Text einfügen und speichern.
 *  2. Oben die Funktion "einrichten" wählen, "Ausführen", Zugriff erlauben.
 *  3. Bereitstellen > Neue Bereitstellung > Web-App. Ausführen als: Ich. Zugriff: Jeder.
 *  4. Die Adresse (endet auf /exec) in adresse.js eintragen.
 *  5. Den Link für die Gemeinde und die Einstellungen zeigt das Blatt "Einstellungen".
 *
 * Funktionen mit _ am Ende sind von außen nicht aufrufbar.
 * Dieses Repository ist öffentlich: Codes, Namen und E-Mail-Adressen stehen nur in der Tabelle.
 */
const SEITE = 'https://saschafilip-design.github.io/Crkva-Frankfurt/';
const ZONE = 'Europe/Berlin';
const SPALTEN = ['id', 'token', 'eingegangen', 'status', 'art', 'datum', 'titel', 'wann', 'ort', 'text',
  'absender', 'bild', 'breite', 'hoehe', 'titel_de', 'wann_de', 'ort_de', 'text_de', 'titel_en', 'wann_en', 'ort_en', 'text_en'];
const LAENGE = { titel: 70, wann: 60, ort: 80, text: 600, absender: 60 };
const BILD_MAX = 3000000; // Zeichen in Base64, etwa 2,2 MB
const AM_TAG = 40; // höchstens so viele Einträge am Tag, Google erlaubt 100 E-Mails am Tag

function einrichten() {
  const ss = SpreadsheetApp.getActive();
  const p = PropertiesService.getScriptProperties();
  p.setProperty('tabelle', ss.getId());
  if (!ss.getSheetByName('Einträge')) {
    const s = ss.insertSheet('Einträge');
    s.appendRow(SPALTEN);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName('Einstellungen')) {
    const code = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    const s = ss.insertSheet('Einstellungen');
    s.getRange(1, 1, 4, 2).setValues([
      ['Freigabe per E-Mail an (mehrere mit Komma)', Session.getEffectiveUser().getEmail()],
      ['Veranstaltungen ohne Freigabe zeigen (ja/nein)', 'nein'],
      ['Code im Link (ändern = alter Link gilt nicht mehr)', "'" + code],
      ['Link für die Gemeinde', '="' + SEITE + 'formular.html#k="&B3']
    ]);
    s.autoResizeColumns(1, 2);
  }
  if (!p.getProperty('ordner')) p.setProperty('ordner', DriveApp.createFolder('Kirchen-App Plakate').getId());
}

/* ---------- Eingang ---------- */

// Für die App: Liste der freigegebenen Veranstaltungen, oder mit ?bild=<id> ein freigegebenes Plakat.
function doGet(e) {
  try {
    const id = e && e.parameter && e.parameter.bild;
    if (id) {
      const z = zeilen_().find(x => x.id === id && oeffentlich_(x) && x.bild);
      return json_(z ? { ok: true, bild: bild_(z) } : { ok: false });
    }
    const cache = CacheService.getScriptCache();
    let t = cache.get('liste');
    if (!t) {
      t = JSON.stringify({ ok: true, ev: zeilen_().filter(oeffentlich_).map(fuerApp_) });
      if (t.length < 90000) cache.put('liste', t, 300);
    }
    return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error(err);
    return json_({ ok: false });
  }
}

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.was === 'neu') return json_(neu_(q));
    if (q.was === 'zeigen') return json_(zeigen_(q));
    if (q.was === 'entscheiden') return json_(entscheiden_(q));
    return json_({ ok: false, fehler: 'was' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, fehler: 'technik' });
  }
}

/* ---------- Ablauf ---------- */

function neu_(q) {
  const ein = einstellungen_();
  if (!ein.code || q.code !== ein.code) return { ok: false, fehler: 'code' };
  const z = { art: q.art === 'dogadjaj' ? 'dogadjaj' : 'drugo' };
  Object.keys(LAENGE).forEach(k => { z[k] = sauber_(q[k], LAENGE[k]); });
  z.datum = z.art === 'dogadjaj' ? String(q.datum || '') : '';
  if (!z.titel || !z.absender) return { ok: false, fehler: 'pflicht' };
  if (z.art === 'dogadjaj' && (!datumGueltig_(z.datum) || z.datum < heute_())) return { ok: false, fehler: 'datum' };
  if (q.bild && (typeof q.bild !== 'string' || q.bild.length > BILD_MAX || !/^\/9j\/[\w+\/=]+$/.test(q.bild)))
    return { ok: false, fehler: 'bild' };

  const uebersetzt = uebersetzen_(z);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const jetzt = Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd HH:mm');
    const alle = zeilen_();
    // Zweimal getippt oder nach einem Funkloch noch einmal gesendet: nicht doppelt eintragen
    const vorgang = /^[\w-]{8,40}$/.test(q.vorgang || '') ? q.vorgang : '';
    if (vorgang && alle.some(x => x.id === vorgang)) return { ok: true };
    if (alle.filter(x => x.eingegangen.slice(0, 10) === jetzt.slice(0, 10)).length >= AM_TAG)
      return { ok: false, fehler: 'voll' };
    Object.assign(z, uebersetzt, {
      id: vorgang || Utilities.getUuid(), token: Utilities.getUuid(), eingegangen: jetzt,
      status: z.art === 'dogadjaj' && ein.direkt ? 'ja' : 'offen', bild: '', breite: '', hoehe: ''
    });
    if (q.bild) {
      const blob = Utilities.newBlob(Utilities.base64Decode(q.bild), 'image/jpeg', (z.datum || jetzt.slice(0, 10)) + '.jpg');
      z.bild = ordner_().createFile(blob).getId();
      z.breite = Math.min(4000, Math.max(1, parseInt(q.breite, 10) || 1));
      z.hoehe = Math.min(4000, Math.max(1, parseInt(q.hoehe, 10) || 1));
    }
    // Der Apostroph sorgt dafür, dass Google alles als Text nimmt und nie als Formel oder Datum
    blatt_().appendRow(SPALTEN.map(k => "'" + z[k]));
    CacheService.getScriptCache().remove('liste');
  } finally {
    lock.releaseLock();
  }
  // Der Eintrag ist gespeichert; klappt die E-Mail nicht, soll das Formular trotzdem "angekommen" melden
  try { mail_(z, ein); } catch (err) { console.error(err); }
  return { ok: true };
}

function zeigen_(q) {
  const z = mitToken_(q.token);
  if (!z) return { ok: false, fehler: 'token' };
  const r = { ok: true, eintrag: fuerApp_(z) };
  Object.assign(r.eintrag, { art: z.art, status: z.status, absender: z.absender, eingegangen: z.eingegangen, vorbei: z.art === 'dogadjaj' && z.datum < heute_() });
  if (z.bild) try { r.bild = bild_(z); } catch (err) { console.error(err); }
  return r;
}

function entscheiden_(q) {
  if (q.status !== 'ja' && q.status !== 'nein') return { ok: false, fehler: 'status' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const z = mitToken_(q.token);
    if (!z) return { ok: false, fehler: 'token' };
    blatt_().getRange(z.zeile, SPALTEN.indexOf('status') + 1).setValue(q.status);
    CacheService.getScriptCache().remove('liste');
    return { ok: true, status: q.status };
  } finally {
    lock.releaseLock();
  }
}

function mail_(z, ein) {
  if (!ein.mails) return;
  const link = SEITE + 'freigabe.html#t=' + z.token;
  const h = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const event = z.art === 'dogadjaj';
  const zeilen = [event && z.datum.split('-').reverse().join('.'), z.wann, z.ort, z.text, 'Von: ' + z.absender].filter(Boolean);
  const satz = !event ? 'Diese Nachricht erscheint nicht von selbst in der App.'
    : z.status === 'ja' ? 'Steht schon in der App. Über den Link kannst du sie wieder herausnehmen.'
    : 'Erscheint erst in der App, wenn du sie freigibst.';
  const mail = {
    to: ein.mails, name: 'Kirchen-App',
    subject: (event ? 'Neue Veranstaltung: ' : 'Neue Nachricht: ') + z.titel,
    body: [z.titel].concat(zeilen, '', satz, link).join('\n'),
    htmlBody: '<div style="font:17px/1.5 sans-serif;max-width:520px"><h2 style="margin:0">' + h(z.titel) + '</h2>' +
      (z.titel_de ? '<p style="margin:0;color:#555">' + h(z.titel_de) + '</p>' : '') +
      '<p>' + zeilen.map(h).join('<br>') + '</p><p>' + satz + '</p>' +
      '<p><a href="' + link + '" style="display:inline-block;background:#7a1230;color:#fff;padding:12px 22px;border-radius:24px;text-decoration:none;font-weight:bold">Ansehen und entscheiden</a></p></div>'
  };
  MailApp.sendEmail(mail);
}

/* ---------- Helfer ---------- */

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function tabelle_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('tabelle')); }
function blatt_() { return tabelle_().getSheetByName('Einträge'); }
function ordner_() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('ordner')); }
function heute_() { return Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd'); }
function bild_(z) { return Utilities.base64Encode(DriveApp.getFileById(z.bild).getBlob().getBytes()); }
function sauber_(s, n) { return String(s == null ? '' : s).replace(/[|\u0000-\u0009\u000b-\u001f]/g, ' ').trim().slice(0, n); }
function oeffentlich_(z) { return z.art === 'dogadjaj' && z.status === 'ja' && datumGueltig_(z.datum) && z.datum >= heute_(); }

function datumGueltig_(s) {
  const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s);
  if (!m) return false;
  const d = new Date(Date.UTC(+m[1], m[2] - 1, +m[3]));
  return d.toISOString().slice(0, 10) === s;
}

function einstellungen_() {
  const w = tabelle_().getSheetByName('Einstellungen').getRange(1, 2, 3, 1).getValues().map(r => String(r[0]).trim());
  return { mails: w[0], direkt: /^ja$/i.test(w[1]), code: w[2] };
}

function zeilen_() {
  return blatt_().getDataRange().getValues().slice(1).map((r, i) => {
    const z = { zeile: i + 2 };
    // Von Hand geänderte Zellen kann Google in ein Datum verwandeln, das kommt hier wieder als Text heraus
    SPALTEN.forEach((k, j) => {
      z[k] = r[j] instanceof Date ? Utilities.formatDate(r[j], ZONE, k === 'eingegangen' ? 'yyyy-MM-dd HH:mm' : k === 'datum' ? 'yyyy-MM-dd' : 'HH:mm') : String(r[j]);
    });
    return z;
  });
}

function mitToken_(t) { return typeof t === 'string' && t.length > 20 ? zeilen_().find(z => z.token === t) : null; }

// Nur diese Felder verlassen die Tabelle, nie Absender oder Token
function fuerApp_(z) {
  const drei = k => [z[k], z[k + '_de'] || z[k], z[k + '_en'] || z[k]];
  return { id: z.id, datum: z.datum, titel: drei('titel'), wann: drei('wann'), ort: drei('ort'), text: drei('text'),
    bild: z.bild ? [Number(z.breite), Number(z.hoehe)] : null };
}

function uebersetzen_(z) {
  const r = {};
  ['titel', 'wann', 'ort', 'text'].forEach(k => ['de', 'en'].forEach(l => {
    r[k + '_' + l] = '';
    const fest = FEST[z[k]];
    if (fest) r[k + '_' + l] = fest[l];
    else if (/[^\d\s.:,\-]/.test(z[k])) try { r[k + '_' + l] = sauber_(LanguageApp.translate(z[k], 'sr', l), 900); } catch (err) { console.error(err); }
  }));
  return r;
}

// Vorschläge aus dem Formular, mit denselben Übersetzungen wie in der App
const FEST = {
  'после Свете литургије': { de: 'nach der Göttlichen Liturgie', en: 'after the Divine Liturgy' },
  'Светосавска сала': { de: 'Sveti-Sava-Saal', en: 'Saint Sava Hall' },
  'у храму': { de: 'in der Kirche', en: 'in the church' }
};
