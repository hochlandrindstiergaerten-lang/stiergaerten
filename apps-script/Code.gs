/**
 * Hof Stiergärten – Vorbestellung
 * Google Apps Script als kostenloses "Backend" für die Webseite.
 *
 * Einrichtung (einmalig):
 *  1. Neue Google-Tabelle anlegen → Erweiterungen → Apps Script → diesen Code einfügen, speichern.
 *  2. Oben die Funktion "setup" auswählen → Ausführen → Berechtigungen erlauben.
 *     Legt die Blätter "Angebote" und "Bestellungen" mit Spalten und Beispieldaten an.
 *  3. Bereitstellen → Neue Bereitstellung → Typ "Web-App"
 *     Ausführen als: Ich   ·   Zugriff: Jeder   → Bereitstellen
 *  4. Die Web-App-URL (endet auf /exec) in der index.html bei CONFIG.apiUrl eintragen.
 *  Nach Code-Änderungen: Bereitstellen → Bereitstellungen verwalten → Bearbeiten → Version "Neu".
 */

const HOF = {
  name: 'Hof Stiergärten',
  antwortAn: '',        // Antwortadresse für Kundenmails, leer = euer Google-Konto
  benachrichtigen: ''   // wer bei neuen Reservierungen eine Mail bekommt, leer = euer Google-Konto
};

const BLATT_ANGEBOTE = 'Angebote';
const BLATT_BESTELLUNGEN = 'Bestellungen';
const SPALTEN_ANGEBOTE = ['id','kategorie','gruppe','gruppe_info','schlachtung','abholung','artikel','einheit',
  'gewicht_kg','preis','preis_je','anzahl_gesamt','manuell_vergeben','aktiv'];
const SPALTEN_BESTELLUNGEN = ['zeitpunkt','bestellnr','artikel_id','artikel','gruppe','anzahl','preis_ca',
  'name','email','telefon','nachricht','status'];

/* ---------- 1. EINMALIG AUSFÜHREN: oben "setup" auswählen → ▶ Ausführen ---------- */
function setup() {
  const a = blatt(BLATT_ANGEBOTE), b = blatt(BLATT_BESTELLUNGEN);
  if (a.getLastRow() <= 1) {
    a.clear();
    a.appendRow(SPALTEN_ANGEBOTE);
    [
      ['R-01','rind','Ochse „Bruno“','Hochlandrind · 3 Jahre','Februar 2027','ab Ende Februar','Mischpaket','Paket ca. 10 kg',10,19.5,'kg',16,0,'ja'],
      ['L-01','lamm','Weidelämmer Januar','Walliser Schwarznase · 2 Lämmer','Januar 2027','ab Mitte Januar','Lammhackfleisch','Packung ca. 500 g',0.5,16,'kg',8,0,'ja'],
      ['L-02','lamm','Weidelämmer Januar','','','','Lammschulter am Stück','Stück ca. 1,2 kg',1.2,24,'kg',4,0,'ja'],
      ['L-03','lamm','Weidelämmer Januar','','','','Lammkeule am Stück','Stück ca. 2,2 kg',2.2,25,'kg',2,0,'ja'],
      ['L-04','lamm','Weidelämmer Januar','','','','Lammkeule in Scheiben','Packung ca. 500 g',0.5,27,'kg',4,0,'ja'],
      ['L-05','lamm','Weidelämmer Januar','','','','Lammgulasch','Packung ca. 500 g',0.5,18,'kg',6,0,'ja'],
      ['L-06','lamm','Weidelämmer Januar','','','','Lammkoteletts','Packung ca. 400 g',0.4,30,'kg',6,0,'ja'],
      ['L-07','lamm','Weidelämmer Januar','','','','Lammrücken','Stück ca. 800 g',0.8,45,'kg',2,0,'ja'],
      ['L-08','lamm','Weidelämmer Januar','','','','Lammfilet','Packung ca. 200 g',0.2,50,'kg',4,0,'ja'],
      ['S-01','schnaps','Aus unserem Streuobst','Aus Äpfeln und Birnen · 40 % vol','','ab sofort','Streuobstbrand','Flasche 0,5 l','',24,'Flasche',40,0,'ja']
    ].forEach(r => a.appendRow(r));
    a.getRange('A:A').setNumberFormat('@'); a.getRange('E:F').setNumberFormat('@');
  }
  if (b.getLastRow() === 0) b.appendRow(SPALTEN_BESTELLUNGEN);
  const leer = SpreadsheetApp.getActive().getSheets().find(x => /^(Tabellenblatt1|Sheet1)$/.test(x.getName()) && x.getLastRow() === 0);
  if (leer) SpreadsheetApp.getActive().deleteSheet(leer);
  SpreadsheetApp.getActive().setActiveSheet(a);
  [a, b].forEach(s => { s.setFrozenRows(1); s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight('bold').setBackground('#e9c77b'); });
  b.getRange('L2:L').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['neu', 'bestätigt', 'abgeholt', 'storniert'], true).build());
  b.getRange('G2:G').setNumberFormat('#,##0.00 €');
}

/* ---------- Webseite lädt Angebote ---------- */
function doGet() {
  return json({ ok: true, items: angebote() });
}

/* ---------- Webseite sendet Reservierung ---------- */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'Ungültige Anfrage.' }); }
  if (d.website) return json({ ok: true, nr: 'OK' });                      // Spam-Falle
  const name = clean(d.name, 100), email = clean(d.email, 150), tel = clean(d.telefon, 50), msg = clean(d.nachricht, 1000);
  if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json({ ok: false, error: 'Bitte Name und gültige E-Mail angeben.' });
  const wunsch = (Array.isArray(d.items) ? d.items : [])
    .map(i => ({ id: String(i.id), anzahl: Math.floor(Number(i.anzahl)) })).filter(i => i.anzahl > 0).slice(0, 50);
  if (!wunsch.length) return json({ ok: false, error: 'Es wurde nichts ausgewählt.' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let nr, zeilen, summe = 0;
  try {
    const bestand = Object.fromEntries(angebote().map(a => [a.id, a]));
    const fehlt = wunsch.filter(w => !bestand[w.id] || bestand[w.id].frei < w.anzahl);
    if (fehlt.length) {
      const namen = fehlt.map(w => bestand[w.id] ? `${bestand[w.id].artikel} (noch ${bestand[w.id].frei})` : 'ein Artikel').join(', ');
      return json({ ok: false, error: `Leider nicht mehr in dieser Menge verfügbar: ${namen}. Bitte Auswahl anpassen.` });
    }
    nr = 'ST-' + Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyMMdd') + '-' + Math.random().toString(36).slice(2, 6).toUpperCase();
    const jetzt = new Date();
    zeilen = wunsch.map(w => {
      const a = bestand[w.id], preis = Math.round(stueckpreis(a) * w.anzahl * 100) / 100;
      summe += preis;
      return [jetzt, nr, a.id, `${a.artikel} (${a.einheit})`, a.gruppe, w.anzahl, preis, name, email, tel, msg, 'neu'];
    });
    const sh = blatt(BLATT_BESTELLUNGEN);
    sh.getRange(sh.getLastRow() + 1, 1, zeilen.length, zeilen[0].length).setValues(zeilen);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  try { mails(nr, name, email, tel, msg, zeilen, summe); } catch (err) { console.error(err); }
  return json({ ok: true, nr: nr, summe: summe });
}

/* ---------- Angebote + freie Mengen berechnen ---------- */
function angebote() {
  const reserviert = {};
  werte(BLATT_BESTELLUNGEN).forEach(b => {
    if (String(b.status).toLowerCase() === 'storniert') return;
    reserviert[b.artikel_id] = (reserviert[b.artikel_id] || 0) + Number(b.anzahl || 0);
  });
  return werte(BLATT_ANGEBOTE)
    .filter(a => a.id && !/^(nein|no|0|false)$/i.test(String(a.aktiv)))
    .map(a => {
      const gesamt = Number(a.anzahl_gesamt) || 0;
      const frei = Math.max(0, gesamt - (Number(a.manuell_vergeben) || 0) - (reserviert[a.id] || 0));
      return {
        id: String(a.id), kategorie: String(a.kategorie).toLowerCase(), gruppe: txt(a.gruppe), gruppe_info: txt(a.gruppe_info),
        schlachtung: txt(a.schlachtung), abholung: txt(a.abholung), artikel: txt(a.artikel), einheit: txt(a.einheit),
        gewicht_kg: Number(String(a.gewicht_kg).replace(',', '.')) || 0, preis: Number(String(a.preis).replace(',', '.')) || 0,
        preis_je: txt(a.preis_je) || 'Stück', gesamt: gesamt, frei: frei
      };
    });
}

function mails(nr, name, email, tel, msg, zeilen, summe) {
  const eur = n => n.toFixed(2).replace('.', ',') + ' €';
  const liste = zeilen.map(z => `• ${z[5]} × ${z[3]} – ${z[4]} – ca. ${eur(z[6])}`).join('\n');
  const opts = { name: HOF.name };
  if (HOF.antwortAn) opts.replyTo = HOF.antwortAn;
  MailApp.sendEmail(email, `Eure Reservierung ${nr} – ${HOF.name}`,
    `Hallo ${name},\n\nvielen Dank für eure Reservierung! Folgendes haben wir für euch vorgemerkt:\n\n${liste}\n\n` +
    `Summe ca. ${eur(summe)} (abgerechnet wird nach tatsächlichem Gewicht, bezahlt bei Abholung).\n\n` +
    `Den genauen Abholtermin schicken wir euch, sobald das Fleisch fertig ist.\n\nViele Grüße\n${HOF.name}`, opts);
  const an = HOF.benachrichtigen || Session.getEffectiveUser().getEmail();
  if (an) MailApp.sendEmail(an, `Neue Reservierung ${nr} von ${name}`,
    `${liste}\n\nSumme ca. ${eur(summe)}\n\nName: ${name}\nE-Mail: ${email}\nTelefon: ${tel}\nNachricht: ${msg}`);
}

/* ---------- Hilfsfunktionen ---------- */
function blatt(n) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(n) || ss.insertSheet(n); }
function werte(n) {
  const v = blatt(n).getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v.shift().map(x => String(x).trim().toLowerCase());
  return v.map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}
function txt(v) { return v instanceof Date ? Utilities.formatDate(v, 'Europe/Berlin', 'dd.MM.yyyy') : String(v ?? '').trim(); }
function clean(v, max) { return String(v ?? '').replace(/^[=+\-@]/, "'$&").trim().slice(0, max); }
function stueckpreis(a) { return a.preis_je.toLowerCase() === 'kg' && a.gewicht_kg ? a.preis * a.gewicht_kg : a.preis; }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
