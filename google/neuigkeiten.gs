/**
 * Neuigkeiten der Gemeinde: nimmt Plakate, PDF-Dateien und kurze Nachrichten aus formular.html an, legt sie in eine Google-Tabelle
 * und schickt eine E-Mail. Auf freigabe.html werden Datum und Titel bestätigt (das Datum liest Google vom Plakat ab),
 * erst danach bekommt die App den Eintrag.
 *
 * Einrichten (einmal, am Computer, im Google-Konto der Kirchen-App):
 *  1. script.new öffnen, alles dort löschen, diesen Text einfügen und speichern.
 *  2. Links bei "Dienste" auf + und "Drive API" hinzufügen (liest das Plakat ab; ohne geht alles andere trotzdem).
 *  3. Oben die Funktion "einrichten" wählen, "Ausführen", Zugriff erlauben. Das legt die Tabelle und den Ordner an.
 *  4. Bereitstellen > Neue Bereitstellung > Web-App. Ausführen als: Ich. Zugriff: Jeder.
 *  5. Die Adresse (endet auf /exec) in adresse.js eintragen.
 *  6. Den Link für die Gemeinde und die Einstellungen zeigt das Blatt "Einstellungen" der neuen Tabelle.
 *
 * Funktionen mit _ am Ende sind von außen nicht aufrufbar.
 * Dieses Repository ist öffentlich: Codes, Namen und E-Mail-Adressen stehen nur in der Tabelle.
 */
const SEITE = 'https://saschafilip-design.github.io/Crkva-Frankfurt/';
const ZONE = 'Europe/Berlin';
const SPALTEN = ['id', 'token', 'eingegangen', 'status', 'datum', 'titel', 'text', 'bild', 'breite', 'hoehe',
  'titel_de', 'text_de', 'titel_en', 'text_en', 'nachricht', 'nachricht_de', 'gelesen', 'pdf'];
const BILD_MAX = 3000000; // Zeichen in Base64, etwa 2,2 MB
const PDF_MAX = 14000000; // etwa 10 MB
const ANFRAGEN_AM_TAG = 15; // Taufe, Hochzeit usw.; ist die Grenze erreicht, nimmt die App wieder die Mail-App des Handys
const AM_TAG = 10; // höchstens so viele Einträge am Tag, Google erlaubt 100 E-Mail-Empfänger am Tag
const RESERVE = 30; // so viele E-Mail-Empfänger am Tag bleiben für Taufe, Hochzeit usw. frei
const LINK_TAGE = 30; // so lange gilt der Link aus der Freigabe-Mail

function einrichten() {
  const p = PropertiesService.getScriptProperties();
  const alt = p.getProperty('tabelle');
  const ss = alt ? SpreadsheetApp.openById(alt) : SpreadsheetApp.create('Kirchen-App Neuigkeiten');
  p.setProperty('tabelle', ss.getId());
  if (!ss.getSheetByName('Einträge')) {
    const s = ss.insertSheet('Einträge');
    s.appendRow(SPALTEN);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName('Einstellungen')) {
    const code = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    const s = ss.insertSheet('Einstellungen');
    s.getRange(1, 1, 3, 2).setValues([
      ['Freigabe per E-Mail an (mehrere mit Komma)', Session.getEffectiveUser().getEmail()],
      ['Code im Link (ändern = alter Link gilt nicht mehr)', "'" + code],
      ['Link für die Gemeinde', '="' + SEITE + 'formular.html#k="&B2']
    ]);
    s.autoResizeColumns(1, 2);
  }
  // Zeile 4 kam später dazu, deshalb auch bei einer vorhandenen Tabelle ergänzen
  const e = ss.getSheetByName('Einstellungen');
  if (!e.getRange(4, 1).getValue()) e.getRange(4, 1).setValue('Anfragen (Taufe, Hochzeit …) an, mehrere mit Komma');
  if (!p.getProperty('ordner')) p.setProperty('ordner', DriveApp.createFolder('Kirchen-App Plakate').getId());
  console.log('Fertig. Tabelle mit den Einstellungen: ' + ss.getUrl());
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
    if (q.was === 'anfrage') return json_(anfrage_(q));
    if (q.was === 'zeigen') return json_(zeigen_(q));
    if (q.was === 'pdf') return json_(pdf_(q));
    if (q.was === 'lesen') return json_(lesen_(q));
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
  const nachricht = sauber_(q.text, 600);
  if (!q.bild && !q.pdf && !nachricht) return { ok: false, fehler: 'leer' };
  if (q.bild && (typeof q.bild !== 'string' || q.bild.length > BILD_MAX || !/^\/9j\/[\w+\/=]+$/.test(q.bild)))
    return { ok: false, fehler: 'bild' };
  if (q.pdf && (typeof q.pdf !== 'string' || q.pdf.length > PDF_MAX || !/^JVBERi[\w+\/=]+$/.test(q.pdf)))
    return { ok: false, fehler: 'pdf' };
  const z = {}, nachricht_de = uebersetzen_(nachricht, 'de');
  let blob = null, pdf = null;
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
    SPALTEN.forEach(k => { z[k] = ''; });
    Object.assign(z, { id: vorgang || Utilities.getUuid(), token: Utilities.getUuid(), eingegangen: jetzt, status: 'offen', nachricht, nachricht_de });
    if (q.bild) {
      blob = Utilities.newBlob(Utilities.base64Decode(q.bild), 'image/jpeg', 'plakat-' + jetzt.slice(0, 10) + '.jpg');
      z.bild = ordner_().createFile(blob).getId();
      z.breite = Math.min(4000, Math.max(1, parseInt(q.breite, 10) || 1));
      z.hoehe = Math.min(4000, Math.max(1, parseInt(q.hoehe, 10) || 1));
    }
    if (q.pdf) {
      pdf = Utilities.newBlob(Utilities.base64Decode(q.pdf), 'application/pdf', 'datei-' + jetzt.slice(0, 10) + '.pdf');
      z.pdf = ordner_().createFile(pdf).getId();
    }
    // Der Apostroph sorgt dafür, dass Google alles als Text nimmt und nie als Formel oder Datum
    blatt_().appendRow(SPALTEN.map(k => "'" + z[k]));
  } finally {
    lock.releaseLock();
  }
  // Der Eintrag ist gespeichert; klappt die E-Mail nicht, soll das Formular trotzdem "angekommen" melden
  try { mail_(z, blob, pdf, ein); } catch (err) { console.error(err); }
  return { ok: true };
}

function zeigen_(q) {
  const z = mitToken_(q.token);
  if (!z) return { ok: false, fehler: 'token' };
  if (abgelaufen_(z)) {
    // Ein alter Link kann nur noch etwas aus der App nehmen, das gerade darin steht
    if (!oeffentlich_(z)) return { ok: false, fehler: 'alt' };
    return { ok: true, eintrag: { status: z.status, eingegangen: z.eingegangen, nachricht: '', nachricht_de: '', datum: z.datum, titel: z.titel, text: z.text, vorbei: false, pdf: false, alt: true } };
  }
  const r = { ok: true, eintrag: {
    status: z.status, eingegangen: z.eingegangen, nachricht: z.nachricht, nachricht_de: z.nachricht_de,
    datum: z.datum, titel: z.titel, text: z.status === 'offen' ? z.nachricht : z.text, vorbei: !!z.datum && z.datum < heute_(), pdf: !!z.pdf } };
  if (z.bild) try { r.bild = bild_(z); } catch (err) { console.error(err); }
  return r;
}

// Das ganze PDF, nur mit dem Link aus der E-Mail; die App bekommt nur das Bild der ersten Seiten
function pdf_(q) {
  const z = mitToken_(q.token);
  return z && z.pdf && !abgelaufen_(z) ? { ok: true, pdf: Utilities.base64Encode(DriveApp.getFileById(z.pdf).getBlob().getBytes()) } : { ok: false, fehler: 'token' };
}

// Liest das Plakat einmal ab und merkt sich den Text; liefert einen Vorschlag fürs Datum und die Zeilen für den Titel
function lesen_(q) {
  const z = mitToken_(q.token);
  if (!z) return { ok: false, fehler: 'token' };
  if (abgelaufen_(z)) return { ok: false, fehler: 'alt' };
  let t = z.gelesen;
  if (!t && z.bild) {
    t = sauber_(plakatText_(z.bild), 3000) || '-';
    setzen_(z, { gelesen: t });
  }
  const zeilen = t.split('\n').map(x => x.trim()).filter(x => x.length > 2 && x.length <= 70 && /[A-Za-zÀ-ž\u0400-\u04ff]{3}/.test(x));
  return { ok: true, datum: datumAus_(t + '\n' + z.nachricht, heute_()), zeilen: zeilen.slice(0, 14) };
}

function plakatText_(id) {
  let doc = null;
  try {
    doc = Drive.Files.create({ name: 'Plakat ablesen', mimeType: 'application/vnd.google-apps.document' },
      DriveApp.getFileById(id).getBlob(), { ocrLanguage: 'sr', fields: 'id' });
    return DocumentApp.openById(doc.id).getBody().getText();
  } catch (err) {
    console.error(err);
    return '';
  } finally {
    if (doc) try { DriveApp.getFileById(doc.id).setTrashed(true); } catch (err) { console.error(err); }
  }
}

// Frühestes Datum ab heute, z. B. 27.12.2026, 27.12. oder 27. децембар; leer, wenn keines dasteht
function datumAus_(t, heute) {
  const MON = ['јан|jan', 'феб|feb', 'мар|mar|mär', 'апр|apr', 'мај|maj|mai', 'јун|jun', 'јул|jul', 'авг|avg|aug', 'сеп|sep', 'окт|okt', 'нов|nov', 'дец|dec|dez'];
  const gefunden = [];
  const dazu = (tag, monat, jahr) => {
    const zwei = n => String(n).padStart(2, '0');
    let s = (jahr ? (jahr.length === 2 ? '20' + jahr : jahr) : heute.slice(0, 4)) + '-' + zwei(monat) + '-' + zwei(tag);
    if (!jahr && s < heute) s = (Number(heute.slice(0, 4)) + 1) + s.slice(4);
    if (datumGueltig_(s) && s >= heute) gefunden.push(s);
  };
  let m;
  const zahl = /(?:^|[^\d.])(\d{1,2})\s?[.\/]\s?(\d{1,2})(?:\s?[.\/]\s?(20\d\d|\d\d(?![\d:.]))|\.)(?!\d)/g;
  while ((m = zahl.exec(t))) dazu(m[1], m[2], m[3]);
  const wort = /(?:^|[^\d.:])(\d{1,2})\.?\s+([A-Za-zä\u0400-\u04ff]{3,10})\.?(?:\s+(20\d\d))?/g;
  while ((m = wort.exec(t))) {
    const i = MON.findIndex(x => x.split('|').some(k => m[2].toLowerCase().indexOf(k) === 0));
    if (i >= 0) dazu(m[1], i + 1, m[3]);
  }
  return gefunden.sort()[0] || '';
}

function entscheiden_(q) {
  if (q.status !== 'ja' && q.status !== 'nein') return { ok: false, fehler: 'status' };
  const neu = { status: q.status };
  if (q.status === 'ja') {
    neu.datum = String(q.datum || '');
    neu.titel = sauber_(q.titel, 70);
    neu.text = sauber_(q.text, 600);
    if (!datumGueltig_(neu.datum) || neu.datum < heute_()) return { ok: false, fehler: 'datum' };
    if (!neu.titel) return { ok: false, fehler: 'titel' };
    ['titel', 'text'].forEach(k => ['de', 'en'].forEach(l => { neu[k + '_' + l] = uebersetzen_(neu[k], l); }));
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const z = mitToken_(q.token);
    if (!z) return { ok: false, fehler: 'token' };
    const war = oeffentlich_(z);
    if (abgelaufen_(z) && !(q.status === 'nein' && war)) return { ok: false, fehler: 'alt' };
    // Nichts kommt unbemerkt in die App: erst die E-Mail an alle, die freigeben dürfen, dann der Eintrag
    if (q.status === 'ja' && !(war && ['datum', 'titel', 'text'].every(k => z[k] === neu[k]))) {
      const mails = einstellungen_().mails;
      if (mails && MailApp.getRemainingDailyQuota() < mails.split(',').length + RESERVE) return { ok: false, fehler: 'voll' };
      meldung_(mails, war ? 'In der Kirchen-App geändert' : 'Neu in der Kirchen-App', neu, z.token);
    } else if (q.status === 'nein' && war) {
      try { meldung_(einstellungen_().mails, 'Aus der Kirchen-App genommen', z, z.token); } catch (err) { console.error(err); }
    }
    setzen_(z, neu);
    CacheService.getScriptCache().remove('liste');
    return { ok: true, status: q.status };
  } finally {
    lock.releaseLock();
  }
}

// Kurze Nachricht nach jeder Entscheidung, damit eine fremde Freigabe sofort auffällt
function meldung_(mails, betreff, e, token) {
  if (!mails) return;
  MailApp.sendEmail({ to: mails, name: 'Kirchen-App', subject: betreff + ': ' + e.titel.replace(/\s+/g, ' '),
    body: [betreff + '.', 'Titel: ' + e.titel + '\nDatum: ' + e.datum.split('-').reverse().join('.') + (e.text ? '\nText: ' + e.text : ''),
      'Wart ihr das nicht? Dann nehmt es hier wieder aus der App und sagt Sascha Bescheid:', SEITE + 'freigabe.html#t=' + token].join('\n\n') });
}

function mail_(z, blob, pdf, ein) {
  if (!ein.mails) return;
  const link = SEITE + 'freigabe.html#t=' + z.token;
  const h = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/\n/g, '<br>');
  const satz = 'Erscheint erst in der App, wenn du es freigibst. Der Link gilt ' + LINK_TAGE + ' Tage.';
  const mail = {
    to: ein.mails, name: 'Kirchen-App',
    subject: pdf ? 'Neues PDF für die Kirchen-App' : blob ? 'Neues Plakat für die Kirchen-App' : 'Neue Nachricht für die Kirchen-App',
    body: [z.nachricht, z.nachricht_de, satz, link].filter(Boolean).join('\n\n'),
    htmlBody: '<div style="font:17px/1.5 sans-serif;max-width:520px">' +
      (z.nachricht ? '<p>' + h(z.nachricht) + '</p>' : '') + (z.nachricht_de ? '<p style="color:#555">' + h(z.nachricht_de) + '</p>' : '') +
      '<p>' + satz + '</p><p><a href="' + link + '" style="display:inline-block;background:#7a1230;color:#fff;padding:12px 22px;border-radius:24px;text-decoration:none;font-weight:bold">Ansehen und freigeben</a></p>' +
      (blob ? '<img src="cid:plakat" style="width:100%;max-width:420px" alt="Plakat">' : '') + '</div>'
  };
  if (pdf) mail.attachments = [pdf];
  if (blob) mail.inlineImages = { plakat: blob };
  MailApp.sendEmail(mail);
}

/* ---------- Anfragen: Taufe, Hochzeit usw. ---------- */

// Schickt die Anfrage aus der App als gestaltete E-Mail an die Pfarrer. Name, Telefon und Nachricht werden nicht in die Tabelle geschrieben.
// Empfänger stehen nur in der Tabelle (B4); von außen lässt sich weder Empfänger noch Betreff frei wählen.
function anfrage_(q) {
  const GRUND = ['Крштење', 'Венчање', 'Освећење за славу', 'Парастос', 'Разговор'];
  const TAG = ['недеља', 'понедељак', 'уторак', 'среда', 'четвртак', 'петак', 'субота'];
  const MONAT = ['јануар', 'фебруар', 'март', 'април', 'мај', 'јун', 'јул', 'август', 'септембар', 'октобар', 'новембар', 'децембар'];
  if (q.web) return { ok: false, fehler: 'web' }; // unsichtbares Feld, das nur Spam-Programme ausfüllen; bei Menschen greift dann der Weg über die Mail-App
  const an = String(tabelle_().getSheetByName('Einstellungen').getRange(4, 2).getValue()).trim();
  if (!an) return { ok: false, fehler: 'aus' };
  const zeile = (s, n) => sauber_(s, n).replace(/\s+/g, ' ');
  const grund = GRUND[Number(q.grund)], name = zeile(q.name, 80), tel = zeile(q.telefon, 40), text = sauber_(q.text, 1000);
  if (!grund || !name || tel.replace(/\D/g, '').length < 6) return { ok: false, fehler: 'leer' };
  let datum = '';
  if (q.datum) {
    if (!datumGueltig_(String(q.datum))) return { ok: false, fehler: 'datum' };
    const d = new Date(q.datum + 'T12:00:00Z');
    datum = TAG[d.getUTCDay()] + ', ' + d.getUTCDate() + '. ' + MONAT[d.getUTCMonth()] + ' ' + d.getUTCFullYear() + '.';
  }
  const vorgang = /^[\w-]{8,40}$/.test(q.vorgang || '') ? 'anfrage-' + q.vorgang : '';
  const cache = CacheService.getScriptCache(), p = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // Zweimal getippt oder nach einem Funkloch noch einmal gesendet: nur eine E-Mail
    if (vorgang && cache.get(vorgang)) return { ok: true };
    const [tag, n] = (p.getProperty('anfragen') || '').split(' '), heute = heute_(), zahl = tag === heute ? Number(n) : 0;
    if (zahl >= ANFRAGEN_AM_TAG || MailApp.getRemainingDailyQuota() < an.split(',').length) return { ok: false, fehler: 'voll' };
    anfrageMail_(an, [['Разлог', grund], ['Име и презиме', name], ['Телефон', tel], ['Жељени датум', datum], ['Порука', text]].filter(x => x[1]), grund + ': ' + name, tel);
    p.setProperty('anfragen', heute + ' ' + (zahl + 1));
    if (vorgang) cache.put(vorgang, '1', 21600);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function anfrageMail_(an, felder, betreff, tel) {
  const h = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/\n/g, '<br>');
  const hinweis = 'Молимо позовите или пишите на наведени телефон. Одговор на овај мејл не стиже особи која је послала упит.';
  MailApp.sendEmail({
    to: an, replyTo: an.split(',')[0].trim(), name: 'Апликација Црква Франкфурт', subject: betreff,
    body: ['Помаже Бог,', 'стигао је нови упит из апликације.', felder.map(f => f[0] + ': ' + f[1]).join('\n'), hinweis].join('\n\n'),
    htmlBody: '<div style="font:17px/1.5 sans-serif;color:#2a1a14;max-width:520px"><p>Помаже Бог,<br>стигао је нови упит из апликације.</p>' +
      '<table cellpadding="0" cellspacing="0" style="width:100%;background:#f8f2e6;border-top:5px solid #7a1230">' +
      felder.map(f => '<tr><td style="padding:12px 18px;border-bottom:1px solid #e6d9c0"><span style="font-size:14px;color:#7a5c48">' + f[0] + '</span><br><b style="font-size:18px">' + h(f[1]) + '</b></td></tr>').join('') +
      '</table><p style="margin:22px 0"><a href="tel:' + tel.replace(/[^\d+]/g, '') + '" style="display:inline-block;background:#7a1230;color:#fff;padding:12px 26px;border-radius:24px;text-decoration:none;font-weight:bold">Позови</a></p>' +
      '<p style="font-size:14px;color:#7a5c48">' + hinweis + '</p></div>'
  });
}

/* ---------- Helfer ---------- */

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function tabelle_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('tabelle')); }
function blatt_() { return tabelle_().getSheetByName('Einträge'); }
function ordner_() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('ordner')); }
function heute_() { return Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd'); }
function bild_(z) { return Utilities.base64Encode(DriveApp.getFileById(z.bild).getBlob().getBytes()); }
function sauber_(s, n) { return String(s == null ? '' : s).replace(/\r\n?/g, '\n').replace(/[|\u0000-\u0009\u000b-\u001f]/g, ' ').trim().slice(0, n); }
function oeffentlich_(z) { return z.status === 'ja' && datumGueltig_(z.datum) && z.datum >= heute_(); }
function setzen_(z, neu) { Object.keys(neu).forEach(k => blatt_().getRange(z.zeile, SPALTEN.indexOf(k) + 1).setValue("'" + neu[k])); }

function datumGueltig_(s) {
  const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s);
  if (!m) return false;
  const d = new Date(Date.UTC(+m[1], m[2] - 1, +m[3]));
  return d.toISOString().slice(0, 10) === s;
}

function einstellungen_() {
  const w = tabelle_().getSheetByName('Einstellungen').getRange(1, 2, 2, 1).getValues().map(r => String(r[0]).trim());
  return { mails: w[0], code: w[1] };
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

function abgelaufen_(z) { return z.eingegangen.slice(0, 10) < Utilities.formatDate(new Date(Date.now() - LINK_TAGE * 864e5), ZONE, 'yyyy-MM-dd'); }
function mitToken_(t) { return typeof t === 'string' && t.length > 20 ? zeilen_().find(z => z.token === t) : null; }

// Nur diese Felder verlassen die Tabelle, nie das Token oder die ursprüngliche Nachricht
function fuerApp_(z) {
  const drei = k => [z[k], z[k + '_de'] || z[k], z[k + '_en'] || z[k]];
  return { id: z.id, datum: z.datum, titel: drei('titel'), text: drei('text'), bild: z.bild ? [Number(z.breite), Number(z.hoehe)] : null };
}

function uebersetzen_(t, sprache) {
  if (!/[^\d\s.:,\-]/.test(t)) return '';
  try { return sauber_(LanguageApp.translate(t, 'sr', sprache), 900); } catch (err) { console.error(err); return ''; }
}
