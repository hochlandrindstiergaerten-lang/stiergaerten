/**
 * Hof Stiergärten – Vorbestellung, Rechnung & Abholbenachrichtigung
 * Google Apps Script, gebunden an die Google-Tabelle.
 *
 * Einrichtung / nach jedem Update dieses Codes:
 *  1. Code komplett ersetzen, speichern.
 *  2. Oben "setup" auswählen → ▶ Ausführen (legt fehlende Blätter/Spalten an, löscht nichts).
 *  3. Bereitstellen → Bereitstellungen verwalten → Stift → Version "Neue Version" → Bereitstellen.
 *     (Erstes Mal: Neue Bereitstellung → Web-App, Ausführen als: Ich, Zugriff: Jeder)
 *  4. Tabelle neu laden → oben erscheint das Menü "Stiergärten".
 */

const HOF = {
  name: 'Hof Stiergärten',
  inhaber: 'Lukas Maurer und Laura Bucher',
  adresse: ['Autenweiler 2', '88697 Bermatingen-Autenweiler'],
  email: 'hochlandrind.stiergaerten@gmail.com',
  abholort: 'bei uns am Hof, Autenweiler 2, 88697 Bermatingen-Autenweiler',
  zahlung: 'Bezahlt wird bei Abholung.',
  bank: { inhaber: '', iban: '', bic: '' },          // NICHT hier eintragen → Blatt "Einstellungen"
  steuernummer: '',                                  // NICHT hier eintragen → Blatt "Einstellungen"
  // Umsatzsteuer nach Durchschnittssätzen (§ 24 UStG). Preise in der Tabelle sind BRUTTO.
  ust: { standard: 7.8, schnaps: 19 },               // Prozent; "schnaps" gilt für Kategorie "schnaps" im Blatt Angebote
  steuerhinweis: 'Umsatzsteuer nach Durchschnittssätzen gemäß § 24 UStG.',
  rechnungsPraefix: 'RE',
  ordner: 'Stiergärten Rechnungen',                  // Ordner in Google Drive für die PDF-Rechnungen
  logoUrl: 'https://www.stiergaerten.de/logo.png',
  webseite: 'https://www.stiergaerten.de/',
  antwortAn: '',        // → Blatt "Einstellungen"
  benachrichtigen: ''   // → Blatt "Einstellungen"
};

const BLATT_ANGEBOTE = 'Angebote';
const BLATT_BESTELLUNGEN = 'Bestellungen';
const BLATT_NEWSLETTER = 'Newsletter';
const BLATT_EINSTELLUNGEN = 'Einstellungen';
const BLATT_STATISTIK = 'Statistik';
const BLATT_PREISLISTE = 'Preisliste';
const BLATT_ARCHIV = 'Archiv';
const SPALTEN_STATISTIK = ['datum', 'seitenaufrufe', 'reservierungen', 'newsletter_anmeldungen'];
// Private Angaben stehen nur im Blatt "Einstellungen" der Tabelle – nie im Code (der liegt öffentlich auf GitHub).
const EINSTELLUNGEN = [
  ['steuernummer', '', 'Steuernummer vom Finanzamt (Pflicht auf Rechnungen über 250 € brutto)'],
  ['iban', '', 'Optional: IBAN für Überweisungen – leer = keine Bankverbindung auf der Rechnung'],
  ['bic', '', 'Optional: BIC'],
  ['kontoinhaber', '', 'Optional: Kontoinhaber'],
  ['antwort_an', '', 'Antwortadresse für Kundenmails, z. B. info@stiergaerten.de – leer = euer Google-Konto'],
  ['benachrichtigen', '', 'Wer bei neuen Reservierungen eine Mail bekommt (mehrere mit Komma) – leer = euer Google-Konto'],
  ['newsletter_test', '', 'Wer den Test-Newsletter bekommt, z. B. lukas@…, laura@… (mit Komma) – leer = wie "benachrichtigen"'],
  ['paypal', '', 'Optional: PayPal-Link für die Bezahlung, z. B. https://paypal.me/stiergaerten'],
  ['ust_standard', 7.8, 'Umsatzsteuer-Durchschnittssatz § 24 UStG in % (Fleisch u. a.)'],
  ['ust_schnaps', 19, 'Umsatzsteuer in % für Kategorie "schnaps"']
];
const SPALTEN_NEWSLETTER = ['email','name','status','angemeldet_am','bestaetigt_am','token'];
const SPALTEN_ANGEBOTE = ['id','kategorie','gruppe','gruppe_info','schlachtung','abholung','artikel','einheit',
  'gewicht_kg','preis','preis_je','anzahl_gesamt','manuell_vergeben','aktiv','newsletter_gesendet','bild'];
const SPALTEN_BESTELLUNGEN = ['zeitpunkt','bestellnr','artikel_id','artikel','gruppe','anzahl','preis_ca',
  'name','email','anschrift','telefon','nachricht','status',
  'einzelpreis','preis_je','gewicht_tatsaechlich_kg','betrag','rechnung_nr','rechnung_am','rabatt_prozent','abholinfo_am'];
const STATUS = ['neu', 'bestätigt', 'abholbereit', 'abgeholt', 'storniert'];

/* ======================= 1. EINMALIG: setup ======================= */
function setup() {
  const ss = SpreadsheetApp.getActive();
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
  // fehlende Spalten hinten ergänzen (bestehende Daten bleiben unberührt)
  const n = blatt(BLATT_NEWSLETTER);
  // Spalte "anschrift" direkt hinter "email" einfügen (Formeln, die auf Bestellungen zeigen, verschiebt Google automatisch mit)
  if (b.getLastRow()) {
    const kb = b.getRange(1, 1, 1, b.getLastColumn()).getValues()[0].map(x => String(x).trim().toLowerCase());
    if (!kb.includes('anschrift') && kb.includes('email')) { b.insertColumnAfter(kb.indexOf('email') + 1); b.getRange(1, kb.indexOf('email') + 2).setValue('anschrift'); }
  }
  [[a, SPALTEN_ANGEBOTE], [b, SPALTEN_BESTELLUNGEN], [n, SPALTEN_NEWSLETTER]].forEach(([sh, spalten]) => {
    const vorhanden = sh.getLastRow() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim().toLowerCase()) : [];
    spalten.filter(s => !vorhanden.includes(s)).forEach(s => sh.getRange(1, vorhanden.push(s)).setValue(s));
  });
  n.setFrozenRows(1); n.getRange(1, 1, 1, n.getLastColumn()).setFontWeight('bold').setBackground('#e9c77b');
  const hn = kopf(n);
  n.getRange(2, hn.status + 1, Math.max(1, n.getMaxRows() - 1), 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['offen', 'aktiv', 'abgemeldet'], true).build());

  const st = blatt(BLATT_STATISTIK);
  if (st.getLastRow() === 0) st.appendRow(SPALTEN_STATISTIK);
  st.setFrozenRows(1); st.getRange(1, 1, 1, SPALTEN_STATISTIK.length).setFontWeight('bold').setBackground('#e9c77b');
  st.getRange('A:A').setNumberFormat('@');
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'statistikSchreiben'))
    ScriptApp.newTrigger('statistikSchreiben').timeBased().everyHours(1).create();

  const ha = kopf(a);
  if ('aktiv' in ha) a.getRange(2, ha.aktiv + 1, Math.max(1, a.getMaxRows() - 1), 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['ja', 'nein', 'intern'], true).setAllowInvalid(true).setHelpText('ja = auf der Webseite · nein = ausgeblendet · intern = nur für Bestellungen von Hand').build());
  const pl = blatt(BLATT_PREISLISTE);
  if (pl.getLastRow() === 0) pl.appendRow(['artikel', 'einheit', 'gewicht_kg', 'preis', 'preis_je', 'kategorie']);

  const es = blatt(BLATT_EINSTELLUNGEN);
  if (es.getLastRow() === 0) es.appendRow(['schluessel', 'wert', 'beschreibung']);
  const da = es.getDataRange().getValues().map(r => String(r[0]));
  EINSTELLUNGEN.filter(([k]) => !da.includes(k)).forEach(r => es.appendRow(r));
  es.setFrozenRows(1); es.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#e9c77b');
  es.getRange('B:B').setNumberFormat('@'); es.setColumnWidth(1, 150); es.setColumnWidth(2, 260); es.setColumnWidth(3, 520);

  const leer = ss.getSheets().find(x => /^(Tabellenblatt1|Sheet1)$/.test(x.getName()) && x.getLastRow() === 0);
  if (leer) ss.deleteSheet(leer);
  [a, b].forEach(s => { s.setFrozenRows(1); s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight('bold').setBackground('#e9c77b'); });

  const h = kopf(b);
  const spalte = n => b.getRange(2, h[n] + 1, Math.max(1, b.getMaxRows() - 1), 1);
  spalte('status').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build());
  spalte('preis_ca').setNumberFormat('#,##0.00 €');
  spalte('einzelpreis').setNumberFormat('#,##0.00 €');
  spalte('betrag').setNumberFormat('#,##0.00 €');
  spalte('gewicht_tatsaechlich_kg').setNumberFormat('0.000');
  spalte('rechnung_am').setNumberFormat('dd.MM.yyyy');
  b.getRange(1, h.rabatt_prozent + 1).setBackground('#c8e6c9').setNote('Optional: Mitarbeiterrabatt in Prozent (z. B. 15) bei einer Zeile der Bestellung eintragen – gilt für die ganze Bestellung.');
  b.getRange(1, h.gewicht_tatsaechlich_kg + 1).setBackground('#c8e6c9').setNote('Hier das tatsächliche Gesamtgewicht dieser Position in kg eintragen (z. B. 2,315). Bei Schnaps leer lassen.');
  ss.setActiveSheet(b);
}

/* ======================= Änderungen in der Tabelle sofort auf der Seite ======================= */
function onEdit(e) {
  try { CacheService.getScriptCache().remove('angebote'); } catch (err) {}
  try { if (e && e.range) preislisteEintragen(e.range); } catch (err) { console.error(err); }
}

// Wird im Blatt Angebote ein Artikel gewählt, werden leere Felder (Einheit, Gewicht, Preis, je) aus der Preisliste eingetragen
function preislisteEintragen(bereich) {
  const sh = bereich.getSheet();
  if (sh.getName() !== BLATT_ANGEBOTE) return;
  const h = kopf(sh);
  if (!('artikel' in h)) return;
  const spalte = h.artikel + 1;
  if (spalte < bereich.getColumn() || spalte > bereich.getLastColumn()) return;
  const pl = SpreadsheetApp.getActive().getSheetByName(BLATT_PREISLISTE);
  if (!pl) return;
  const liste = {};
  werte(BLATT_PREISLISTE).forEach(p => { if (p.artikel) liste[txt(p.artikel).toLowerCase()] = p; });
  const felder = ['einheit', 'gewicht_kg', 'preis', 'preis_je', 'kategorie'].filter(k => k in h);
  for (let z = Math.max(2, bereich.getRow()); z <= bereich.getLastRow(); z++) {
    const art = txt(sh.getRange(z, spalte).getValue()).toLowerCase(), p = liste[art];
    if (!p) continue;
    felder.forEach(k => { const c = sh.getRange(z, h[k] + 1); if (c.getValue() === '' && p[k] !== '' && p[k] !== undefined) c.setValue(p[k]); });
  }
}

/* ======================= Menü in der Tabelle ======================= */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Stiergärten')
    .addItem('Neues Angebot anlegen…', 'angebotDialog')
    .addItem('Bestellung eintragen (Telefon, persönlich)…', 'bestellungDialog')
    .addItem('Abgeschlossene Angebote archivieren…', 'archivieren')
    .addSeparator()
    .addItem('Abholtermin mitteilen (ohne Rechnung)…', 'abholinfoDialog')
    .addItem('Rechnungsvorschau (markierte Bestellung)', 'vorschauMarkiert')
    .addItem('Rechnung + Abholung senden (markierte Bestellung)…', 'rechnungMarkiert')
    .addItem('Alle fertig gewogenen Bestellungen abrechnen…', 'rechnungAlle')
    .addSeparator()
    .addItem('Newsletter: Test an uns schicken', 'newsletterTest')
    .addItem('Newsletter: neue Angebote verschicken…', 'newsletterSenden')
    .addItem('Statistik jetzt aktualisieren', 'statistikSchreiben')
    .addSeparator()
    .addItem('Tabelle einrichten / aktualisieren', 'setup')
    .addToUi();
}

function vorschauMarkiert() {
  const nr = markierteNr(); if (!nr) return;
  let r = berechne(nr, { renr: markierteRenr() });
  if (r.fehlend.length && !r.renr) r = berechne(nr, { nurGewogen: true });
  const html = rechnungHtml(r, 'VORSCHAU', new Date(), '(Abholtermin wird beim Senden abgefragt)');
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(820).setHeight(900), `Vorschau ${nr}`);
}

function rechnungMarkiert() {
  const ui = SpreadsheetApp.getUi();
  const nr = markierteNr(); if (!nr) return;
  let r = berechne(nr, { renr: markierteRenr() });
  if (r.fehlend.length && !r.renr) {
    const t = berechne(nr, { nurGewogen: true });
    if (ui.alert('Teilrechnung?', `Bei ${nr} fehlen noch Gewichte für:\n• ${r.fehlend.join('\n• ')}\n\nJetzt eine Teilrechnung nur für die fertigen Positionen schicken (${eur(t.summe)})?\n` +
        `Die übrigen bleiben offen und bekommen später eine eigene Rechnung.`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    r = t;
  }
  if (r.renr && ui.alert('Schon verschickt', `Rechnung ${r.renr} (${nr}) wurde bereits verschickt. Nochmal senden (gleiche Nummer)?`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const abholung = frageAbholung(); if (abholung === null) return;
  sende(r, abholung);
  ui.alert(/@/.test(r.kunde.email) ? 'Verschickt' : 'Rechnung erstellt', (/@/.test(r.kunde.email) ? `Rechnung ${r.renr} und Abholbenachrichtigung gingen an ${r.kunde.email}.` : `Rechnung ${r.renr} wurde erstellt. Ohne E-Mail-Adresse wurde nichts verschickt – bitte ausdrucken oder selbst weitergeben.`) + `\nPDF liegt im Drive-Ordner „${HOF.ordner}“.`, ui.ButtonSet.OK);
}

function rechnungAlle() {
  const ui = SpreadsheetApp.getUi();
  const nrs = [...new Set(bestellungen().rows.filter(x => x.v.bestellnr && !x.v.rechnung_nr && !istStorniert(x.v)).map(x => String(x.v.bestellnr)))];
  const fertig = [], offen = [];
  nrs.forEach(nr => { const r = berechne(nr); (r.fehlend.length ? offen : fertig).push(r); });
  if (!fertig.length) return ui.alert('Nichts zu tun', offen.length ? `Bei ${offen.length} Bestellung(en) fehlen noch Gewichte.` : 'Keine offenen Bestellungen.', ui.ButtonSet.OK);
  const liste = fertig.map(r => `• ${r.nr} – ${r.kunde.name} – ${eur(r.summe)}`).join('\n');
  if (ui.alert('Rechnungen senden?', `${fertig.length} Bestellung(en) sind vollständig gewogen:\n\n${liste}` +
      (offen.length ? `\n\nÜbersprungen (Gewicht fehlt): ${offen.map(r => r.nr).join(', ')}` : ''), ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  const abholung = frageAbholung(); if (abholung === null) return;
  const fehler = [];
  fertig.forEach(r => { try { sende(r, abholung); } catch (e) { fehler.push(`${r.nr}: ${e.message}`); } });
  ui.alert('Fertig', `${fertig.length - fehler.length} Rechnung(en) verschickt.` + (fehler.length ? '\n\nFehler:\n' + fehler.join('\n') : ''), ui.ButtonSet.OK);
}

/* ======================= Abholtermin mitteilen (noch ohne Gewichte/Rechnung) ======================= */
function abholinfoOffen() {
  const B = bestellungen();
  return B.rows.filter(x => x.v.bestellnr && !x.v.rechnung_nr && !istStorniert(x.v) && String(x.v.status || '').toLowerCase() !== 'abgeholt');
}

function abholinfoDialog() {
  const offen = abholinfoOffen(), g = {};
  offen.forEach(x => {
    const k = txt(x.v.gruppe) || '(ohne Gruppe)';
    g[k] = g[k] || { gruppe: k, nrs: {}, schon: {} };
    g[k].nrs[x.v.bestellnr] = 1;
    if (x.v.abholinfo_am) g[k].schon[x.v.bestellnr] = 1;
  });
  const liste = Object.values(g).map(x => ({ gruppe: x.gruppe, n: Object.keys(x.nrs).length, schon: Object.keys(x.schon).length }));
  if (!liste.length) return SpreadsheetApp.getUi().alert('Keine offenen Bestellungen', 'Es gibt keine Bestellungen ohne Rechnung, die noch abgeholt werden müssen.', SpreadsheetApp.getUi().ButtonSet.OK);
  const daten = JSON.stringify(liste).replace(/</g, '\\u003c');
  const html = `<!DOCTYPE html><html><head><base target="_top"><style>
    body{font-family:Arial,sans-serif;font-size:13px;color:#1b2a21;margin:0;padding:4px 2px}
    label{display:block;margin:4px 0}.feld{display:grid;gap:3px;font-weight:bold;font-size:12px;margin-top:12px}
    input[type=text],textarea{font:13px Arial;padding:6px;border:1px solid #ccc;border-radius:4px;width:100%;box-sizing:border-box}
    .klein{color:#5b6a5f;font-size:12px;font-weight:normal}
    .fuss{display:flex;gap:8px;justify-content:flex-end;align-items:center;margin-top:14px}
    button{font:bold 14px Arial;padding:10px 18px;border:0;border-radius:6px;background:#c8332b;color:#fff;cursor:pointer}
    button.sek{background:#eee;color:#333}#msg{font-weight:bold;margin-right:auto}</style></head><body>
    <b>Für welche Angebote?</b> <span class="klein">(alle offenen Bestellungen ohne Rechnung)</span>
    <div id="gr"></div>
    <div class="feld">Abholtermin<input type="text" id="termin" placeholder="z. B. Samstag, 19.12., 10–12 Uhr"></div>
    <div class="feld">Zusätzlicher Hinweis (optional)<textarea id="zusatz" rows="2" placeholder="z. B. Bitte eine Kühltasche mitbringen."></textarea></div>
    <div class="fuss"><span id="msg"></span><button class="sek" id="test">Erst an uns testen</button><button id="los">An Kunden senden</button></div>
    <script>
      const L = ${daten}, $ = id => document.getElementById(id);
      $('gr').innerHTML = L.map((x, i) => '<label><input type="checkbox" value="' + i + '"> ' + x.gruppe.replace(/[&<>]/g, '') +
        ' <span class="klein">– ' + x.n + ' Bestellung(en)' + (x.schon ? ', davon ' + x.schon + ' schon informiert' : '') + '</span></label>').join('');
      function los(test) {
        const gruppen = [...document.querySelectorAll('#gr input:checked')].map(c => L[c.value].gruppe);
        const termin = $('termin').value.trim();
        if (!gruppen.length) return $('msg').textContent = 'Bitte mindestens ein Angebot ankreuzen.';
        if (!termin) return $('msg').textContent = 'Bitte den Abholtermin eintragen.';
        if (!test && !confirm('Mail jetzt an die Kunden schicken?')) return;
        $('msg').textContent = 'Wird gesendet…'; $('los').disabled = $('test').disabled = true;
        google.script.run.withSuccessHandler(t => { $('msg').textContent = t; $('los').disabled = $('test').disabled = false; })
          .withFailureHandler(e => { $('msg').textContent = 'Fehler: ' + e.message; $('los').disabled = $('test').disabled = false; })
          .abholinfoSenden({ gruppen, termin, zusatz: $('zusatz').value, test });
      }
      $('los').onclick = () => los(false); $('test').onclick = () => los(true);
    </script></body></html>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(440), 'Abholtermin mitteilen');
}

function abholinfoSenden(d) {
  ladeEinstellungen();
  const gruppen = (d.gruppen || []).map(String), termin = clean(d.termin, 200), zusatz = clean(d.zusatz, 600);
  if (!gruppen.length || !termin) throw new Error('Angebot und Abholtermin angeben.');
  const B = bestellungen();
  const best = {};
  abholinfoOffen().filter(x => gruppen.includes(txt(x.v.gruppe) || '(ohne Gruppe)')).forEach(x => {
    const nr = String(x.v.bestellnr);
    (best[nr] = best[nr] || { nr, name: txt(x.v.name), email: txt(x.v.email), zeilen: [] }).zeilen.push(x);
  });
  const liste = Object.values(best);
  const opts = { name: HOF.name };
  if (HOF.antwortAn) opts.replyTo = HOF.antwortAn;
  if (d.test) {
    const an = (HOF.newsletterTest || HOF.benachrichtigen || Session.getEffectiveUser().getEmail()).split(/[,;\s]+/).filter(x => x.includes('@'));
    const b = liste[0];
    an.forEach(m => sendeMail(m, '[TEST] ' + abholinfoBetreff(termin), abholinfoText(b, termin, zusatz), Object.assign({ htmlBody: abholinfoHtml(b, termin, zusatz) }, opts)));
    return `Test (Beispiel: ${b.nr}, ${b.name}) ging an ${an.join(', ')}. ${liste.length} Kunden würden eine Mail bekommen.`;
  }
  const heute = new Date(); let n = 0; const ohne = [];
  liste.forEach(b => {
    if (/@/.test(b.email)) { sendeMail(b.email, abholinfoBetreff(termin), abholinfoText(b, termin, zusatz), Object.assign({ htmlBody: abholinfoHtml(b, termin, zusatz) }, opts)); n++; }
    else ohne.push(`${b.nr} ${b.name}`);
    b.zeilen.forEach(z => B.sh.getRange(z.r, B.h.abholinfo_am + 1).setValue(heute));
  });
  SpreadsheetApp.flush();
  return `${n} Mail(s) verschickt.` + (ohne.length ? ` Ohne E-Mail (bitte anrufen): ${ohne.join(', ')}` : '');
}

function abholinfoBetreff(termin) { return `Abholung deiner Bestellung: ${termin} – ${HOF.name}`; }
function abholinfoZeile(z) { return `${zahl(z.v.anzahl) || 1} × ${txt(z.v.artikel)}${z.v.preis_ca ? ' – ca. ' + eur(zahl(z.v.preis_ca)) : ''}`; }

function abholinfoText(b, termin, zusatz) {
  return `Hallo ${b.name},\n\ndeine Bestellung ${b.nr} kann abgeholt werden:\n\n${termin}\n${HOF.abholort}\n\n` +
    b.zeilen.map(z => '• ' + abholinfoZeile(z)).join('\n') +
    `\n\nDie Preise sind noch ungefähr – den genauen Betrag bekommst du, sobald alles gewogen ist.` +
    (zusatz ? `\n\n${zusatz}` : '') + `\n\nViele Grüße\n${HOF.inhaber}\n${HOF.name}`;
}

function abholinfoHtml(b, termin, zusatz) {
  const e = esc;
  return `<div style="font-family:Arial,sans-serif;font-size:15px;color:#1b2a21;max-width:560px">
    <p>Hallo ${e(b.name)},</p><p><b>deine Bestellung ${e(b.nr)} kann abgeholt werden:</b></p>
    <p style="background:#f6efdc;padding:12px;border-radius:6px"><b>${e(termin)}</b><br>${e(HOF.abholort)}</p>
    <ul style="padding-left:20px">${b.zeilen.map(z => `<li>${e(abholinfoZeile(z))}</li>`).join('')}</ul>
    <p style="color:#5b6a5f;font-size:13px">Die Preise sind noch ungefähr – den genauen Betrag bekommst du, sobald alles gewogen ist.</p>
    ${zusatz ? `<p>${e(zusatz).replace(/\n/g, '<br>')}</p>` : ''}
    <p>Viele Grüße<br>${e(HOF.inhaber)}<br>${e(HOF.name)}</p></div>`;
}

/* ======================= Eingabemaske: neues Angebot ======================= */
const ID_PRAEFIX = { lamm: 'L', rind: 'R', schnaps: 'S', fell: 'F', eier: 'E', weihnachten: 'W' };

function angebotDialog() {
  const liste = SpreadsheetApp.getActive().getSheetByName(BLATT_PREISLISTE) ? werte(BLATT_PREISLISTE).filter(p => p.artikel) : [];
  const gruppen = [...new Set(werte(BLATT_ANGEBOTE).map(a => txt(a.gruppe)).filter(Boolean))];
  const daten = JSON.stringify({ liste: liste.map(p => ({ artikel: txt(p.artikel), einheit: txt(p.einheit), gewicht_kg: zahl(p.gewicht_kg), preis: zahl(p.preis), preis_je: txt(p.preis_je) || 'kg', kategorie: txt(p.kategorie).toLowerCase() })), gruppen })
    .replace(/</g, '\\u003c');
  const html = `<!DOCTYPE html><html><head><base target="_top"><style>
    body{font-family:Arial,sans-serif;font-size:13px;color:#1b2a21;margin:0;padding:4px 2px}
    h3{margin:14px 0 6px;font-size:14px}.kopf{display:grid;grid-template-columns:repeat(3,1fr);gap:8px 12px}
    label{display:grid;gap:3px;font-weight:bold;font-size:12px}input,select{font:13px Arial;padding:6px;border:1px solid #ccc;border-radius:4px}
    table{width:100%;border-collapse:collapse}th{text-align:left;font-size:12px;border-bottom:2px solid #1f3a2b;padding:4px}
    td{padding:3px 4px;border-bottom:1px solid #eee}td input{width:100%;box-sizing:border-box}
    tr.an{background:#f6efdc}.n{width:70px}.e{width:150px}.p{width:70px}.k{width:20px}
    .fuss{display:flex;justify-content:space-between;align-items:center;margin-top:12px;position:sticky;bottom:0;background:#fff;padding:8px 0}
    button{font:bold 14px Arial;padding:10px 18px;border:0;border-radius:6px;background:#c8332b;color:#fff;cursor:pointer}
    button.sek{background:#eee;color:#333}#msg{font-weight:bold}</style></head><body>
    <div class="kopf">
      <label>Kategorie<select id="kat"><option value="lamm">Lamm</option><option value="rind">Rind</option><option value="schnaps">Schnaps</option>
        <option value="fell">Fell</option><option value="eier">Eier</option><option value="weihnachten">Weihnachtsspecial</option></select></label>
      <label>Gruppe (Überschrift der Box)<input id="gruppe" list="gl" placeholder="z. B. Weidelämmer Januar"><datalist id="gl"></datalist></label>
      <label>Beschreibung<input id="info" placeholder="z. B. 3 Lämmer"></label>
      <label>Abholung<input id="abholung" placeholder="z. B. ca. 20.–22.01."></label>
      <label>Schlachtung (nur intern)<input id="schlachtung" placeholder="z. B. Januar 2027"></label>
      <label>Sichtbar auf der Seite<select id="aktiv"><option value="ja">ja, sofort</option><option value="nein">nein, erst vorbereiten</option><option value="intern">intern, nur für Bestellungen von Hand</option></select></label>
    </div>
    <h3>Stücke – Anzahl eintragen, Packungsgröße und Preis bei Bedarf anpassen</h3>
    <table><thead><tr><th class="k"></th><th>Artikel</th><th class="n">Anzahl</th><th class="e">Einheit</th><th class="n">Gewicht kg</th><th class="p">Preis €</th><th>je</th></tr></thead><tbody id="tb"></tbody></table>
    <div class="fuss"><span id="msg"></span><span><button class="sek" onclick="google.script.host.close()">Abbrechen</button> <button id="go" onclick="speichern()">Angebot anlegen</button></span></div>
    <script>
      const D = ${daten};
      document.getElementById('gl').innerHTML = D.gruppen.map(g => '<option value="' + g.replace(/"/g,'&quot;') + '">').join('');
      const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
      document.getElementById('tb').innerHTML = D.liste.map((p, i) => '<tr id="r' + i + '" data-kat="' + esc(p.kategorie) + '"><td><input type="checkbox" id="c' + i + '" onchange="mark(' + i + ')"></td><td>' + esc(p.artikel) +
        '</td><td><input type="number" min="0" id="a' + i + '" oninput="auto(' + i + ')"></td><td><input id="e' + i + '" value="' + esc(p.einheit) + '"></td>' +
        '<td><input type="number" step="0.01" id="g' + i + '" value="' + (p.gewicht_kg || '') + '"></td><td><input type="number" step="0.1" id="p' + i + '" value="' + p.preis + '"></td><td>' + esc(p.preis_je) + '</td></tr>').join('');
      function filtern(){ const k = document.getElementById('kat').value;
        D.liste.forEach((p, i) => { const sicht = !p.kategorie || p.kategorie === k || k === 'weihnachten';
          document.getElementById('r' + i).style.display = sicht ? '' : 'none'; if (!sicht) { document.getElementById('c' + i).checked = false; document.getElementById('a' + i).value = ''; mark(i); } }); }
      document.getElementById('kat').onchange = filtern; filtern();
      function auto(i){ const c = document.getElementById('c' + i); c.checked = Number(document.getElementById('a' + i).value) > 0; mark(i); }
      function mark(i){ document.getElementById('r' + i).className = document.getElementById('c' + i).checked ? 'an' : ''; }
      function speichern(){
        const v = id => document.getElementById(id).value.trim();
        const zeilen = D.liste.map((p, i) => ({ p, an: document.getElementById('c' + i).checked, anzahl: Number(v('a' + i)) || 0,
          einheit: v('e' + i), gewicht_kg: v('g' + i), preis: v('p' + i) })).filter(z => z.an && z.anzahl > 0)
          .map(z => ({ artikel: z.p.artikel, anzahl: z.anzahl, einheit: z.einheit,
            gewicht_kg: Number(z.gewicht_kg) || '', preis: Number(z.preis), preis_je: z.p.preis_je }));
        const msg = document.getElementById('msg');
        if (!v('gruppe')) { msg.textContent = 'Bitte eine Gruppe angeben.'; return; }
        if (!zeilen.length) { msg.textContent = 'Bitte bei mindestens einem Stück eine Anzahl eintragen.'; return; }
        document.getElementById('go').disabled = true; msg.textContent = 'Wird gespeichert …';
        google.script.run.withSuccessHandler(n => { msg.textContent = n + ' Stücke angelegt.'; setTimeout(() => google.script.host.close(), 1200); })
          .withFailureHandler(e => { msg.textContent = 'Fehler: ' + e.message; document.getElementById('go').disabled = false; })
          .angebotSpeichern({ kategorie: v('kat'), gruppe: v('gruppe'), gruppe_info: v('info'), abholung: v('abholung'), schlachtung: v('schlachtung'), aktiv: v('aktiv'), zeilen });
      }
    </script></body></html>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(920).setHeight(680), 'Neues Angebot anlegen');
}

function angebotSpeichern(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = blatt(BLATT_ANGEBOTE), h = kopf(sh), breite = sh.getLastColumn();
    const kat = String(d.kategorie || 'lamm').toLowerCase(), pre = ID_PRAEFIX[kat] || kat.charAt(0).toUpperCase();
    let max = 0;
    // höchste Nummer aus Angeboten UND bisherigen Bestellungen – so wird eine ID nie wiederverwendet
    const re = new RegExp('^' + pre + '-(\\d+)$');
    const pruefe = v => { const m = String(v).trim().match(re); if (m) max = Math.max(max, Number(m[1])); };
    sh.getDataRange().getValues().slice(1).forEach(r => pruefe(r[h.id]));
    werte(BLATT_BESTELLUNGEN).forEach(b => pruefe(b.artikel_id));
    if (SpreadsheetApp.getActive().getSheetByName(BLATT_ARCHIV)) werte(BLATT_ARCHIV).forEach(a => pruefe(a.id));
    const merk = Number(PropertiesService.getScriptProperties().getProperty('id_' + pre) || 0);
    max = Math.max(max, merk);
    const zeilen = (d.zeilen || []).map((z, i) => {
      const r = new Array(breite).fill('');
      const werteZeile = { id: pre + '-' + String(max + i + 1).padStart(2, '0'), kategorie: kat, gruppe: d.gruppe,
        gruppe_info: i === 0 ? d.gruppe_info : '', abholung: i === 0 ? d.abholung : '', schlachtung: i === 0 ? d.schlachtung : '',
        artikel: z.artikel, einheit: z.einheit, gewicht_kg: z.gewicht_kg, preis: z.preis, preis_je: z.preis_je || 'kg', anzahl_gesamt: z.anzahl,
        manuell_vergeben: 0, aktiv: ['nein', 'intern'].includes(d.aktiv) ? d.aktiv : 'ja' };
      Object.keys(werteZeile).forEach(k => { if (k in h) r[h[k]] = werteZeile[k]; });
      return r;
    });
    if (!zeilen.length) throw new Error('Keine Stücke ausgewählt.');
    PropertiesService.getScriptProperties().setProperty('id_' + pre, String(max + zeilen.length));
    // erste wirklich leere Zeile suchen (Spalte id), damit Formelspalten nicht stören
    const ids = sh.getRange(1, h.id + 1, sh.getMaxRows(), 1).getValues();
    let start = ids.length; while (start > 1 && ids[start - 1][0] === '') start--;
    // nur bis zur letzten befüllten Spalte schreiben – Formelspalten (bestellt, noch_frei) bleiben unberührt
    const bis = Math.max(...['id','kategorie','gruppe','gruppe_info','schlachtung','abholung','artikel','einheit','gewicht_kg','preis','preis_je','anzahl_gesamt','manuell_vergeben','aktiv'].filter(k => k in h).map(k => h[k])) + 1;
    sh.getRange(start + 1, 1, zeilen.length, bis).setValues(zeilen.map(r => r.slice(0, bis)));
    try { CacheService.getScriptCache().remove('angebote'); } catch (err) {}
    return zeilen.length;
  } finally { lock.releaseLock(); }
}

/* ======================= Eingabemaske: Bestellung von Hand ======================= */
function bestellungDialog() {
  const aus = a => ({ id: a.id, gruppe: a.gruppe, artikel: a.artikel, einheit: a.einheit, preis: a.preis, preis_je: a.preis_je, frei: a.frei, stueck: stueckpreis(a) });
  const alle = angebote(true).filter(a => a.frei > 0);
  const liste = SpreadsheetApp.getActive().getSheetByName(BLATT_PREISLISTE) ? werte(BLATT_PREISLISTE).filter(p => p.artikel).map(p => {
    const kat = txt(p.kategorie);
    const a = { id: 'PL:' + txt(p.artikel), gruppe: kat ? kat.charAt(0).toUpperCase() + kat.slice(1) : 'Preisliste', artikel: txt(p.artikel), einheit: txt(p.einheit), preis: zahl(p.preis),
      preis_je: txt(p.preis_je) || 'kg', gewicht_kg: zahl(p.gewicht_kg), frei: '' };
    return aus(a); }) : [];
  const daten = JSON.stringify([
    { titel: 'Auf der Webseite', items: alle.filter(a => a.aktiv === 'ja' || !/^(nein|no|0|false|intern)$/.test(a.aktiv)).map(aus) },
    { titel: 'Nicht sichtbar / intern', items: alle.filter(a => /^(nein|no|0|false|intern)$/.test(a.aktiv)).map(aus) },
    { titel: 'Aus der Preisliste (ohne Bestand)', items: liste.sort((x, y) => x.gruppe.localeCompare(y.gruppe)) }
  ].filter(g => g.items.length)).replace(/</g, '\\u003c');
  const html = `<!DOCTYPE html><html><head><base target="_top"><style>
    body{font-family:Arial,sans-serif;font-size:13px;color:#1b2a21;margin:0;padding:4px 2px}
    .kopf{display:grid;grid-template-columns:repeat(2,1fr);gap:8px 12px}label{display:grid;gap:3px;font-weight:bold;font-size:12px}
    input,textarea{font:13px Arial;padding:6px;border:1px solid #ccc;border-radius:4px}
    h3{margin:14px 0 6px;font-size:14px}table{width:100%;border-collapse:collapse}th{text-align:left;font-size:12px;border-bottom:2px solid #1f3a2b;padding:4px}
    td{padding:4px;border-bottom:1px solid #eee}td.n{text-align:right;white-space:nowrap}td input{width:64px}tr.an{background:#f6efdc}
    .g{font-size:11px;color:#5b6a5f}.fuss{display:flex;justify-content:space-between;align-items:center;margin-top:12px;position:sticky;bottom:0;background:#fff;padding:8px 0}
    button{font:bold 14px Arial;padding:10px 18px;border:0;border-radius:6px;background:#c8332b;color:#fff;cursor:pointer}button.sek{background:#eee;color:#333}
    #msg{font-weight:bold}.chk{display:flex;gap:6px;align-items:center;font-weight:normal}</style></head><body>
    <div class="kopf">
      <label>Name*<input id="name"></label><label>Telefon<input id="tel"></label>
      <label>E-Mail (für Bestätigung und Rechnung)<input id="mail" type="email"></label><label>Notiz<input id="msg2" placeholder="z. B. hat bar angezahlt"></label>
      <label style="grid-column:1/-1">Anschrift für die Rechnung (optional, z. B. bei Geschäftskunden oder über 250 €)<textarea id="adr" rows="2" placeholder="Straße Nr., PLZ Ort"></textarea></label>
    </div>
    <label class="chk" style="margin-top:8px"><input type="checkbox" id="best" checked> Bestätigungsmail an den Kunden schicken (nur mit E-Mail)</label>
    <h3>Stücke</h3>
    <table><thead><tr><th>Artikel</th><th>Packung</th><th>Preis</th><th>frei</th><th>Anzahl</th><th>ca.</th></tr></thead><tbody id="tb"></tbody></table>
    <div class="fuss"><span id="msg"></span><span><button class="sek" onclick="google.script.host.close()">Abbrechen</button> <button id="go" onclick="speichern()">Bestellung eintragen</button></span></div>
    <script>
      const D = ${daten};
      const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
      const eur = n => n.toFixed(2).replace('.', ',') + ' €';
      const G = D; const L = []; G.forEach(g => g.items.forEach(a => L.push(a)));
      let k = 0;
      document.getElementById('tb').innerHTML = G.length ? G.map(g => '<tr><td colspan="6" style="background:#1f3a2b;color:#fff;font-weight:bold">' + esc(g.titel) + '</td></tr>' +
        g.items.map(a => { const i = k++; return '<tr id="r' + i + '"><td>' + esc(a.artikel) + '<div class="g">' + esc(a.gruppe) + '</div></td><td>' + esc(a.einheit) +
        '</td><td class="n">' + eur(a.preis) + ' / ' + esc(a.preis_je) + '</td><td class="n">' + (a.frei === '' ? '–' : a.frei) + '</td><td><input type="number" min="0"' + (a.frei === '' ? '' : ' max="' + a.frei + '"') + ' id="a' + i +
        '" oninput="sum()"></td><td class="n" id="s' + i + '"></td></tr>'; }).join('')).join('') : '<tr><td colspan="6">Gerade ist nichts frei.</td></tr>';
      function sum(){ let t = 0; L.forEach((a, i) => { const n = Number(document.getElementById('a' + i).value) || 0; t += n * a.stueck;
        document.getElementById('s' + i).textContent = n ? eur(n * a.stueck) : ''; document.getElementById('r' + i).className = n ? 'an' : ''; });
        document.getElementById('msg').textContent = t ? 'Summe ca. ' + eur(t) : ''; }
      function speichern(){
        const v = id => document.getElementById(id).value.trim(), msg = document.getElementById('msg');
        const items = L.map((a, i) => ({ id: a.id, anzahl: Number(document.getElementById('a' + i).value) || 0 })).filter(x => x.anzahl > 0);
        if (!v('name')) { msg.textContent = 'Bitte einen Namen angeben.'; return; }
        if (!items.length) { msg.textContent = 'Bitte mindestens eine Anzahl eintragen.'; return; }
        document.getElementById('go').disabled = true; msg.textContent = 'Wird gespeichert …';
        google.script.run.withSuccessHandler(nr => { msg.textContent = 'Eingetragen: ' + nr; setTimeout(() => google.script.host.close(), 1500); })
          .withFailureHandler(e => { msg.textContent = e.message; document.getElementById('go').disabled = false; })
          .bestellungSpeichern({ name: v('name'), telefon: v('tel'), email: v('mail'), nachricht: v('msg2'), anschrift: v('adr'), mail: document.getElementById('best').checked, items });
      }
    </script></body></html>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(860).setHeight(660), 'Bestellung eintragen');
}

function bestellungSpeichern(d) {
  ladeEinstellungen();
  const name = clean(d.name, 100), email = clean(d.email, 150), tel = clean(d.telefon, 50), msg = clean(d.nachricht, 1000);
  const anschrift = String(d.anschrift || '').split(/\r?\n/).map(x => clean(x, 120)).filter(Boolean).slice(0, 4).join('\n');
  if (!name) throw new Error('Bitte einen Namen angeben.');
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Die E-Mail-Adresse sieht nicht gültig aus.');
  const wunsch = (d.items || []).map(i => ({ id: String(i.id), anzahl: Math.floor(Number(i.anzahl)) })).filter(i => i.anzahl > 0);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let nr, zeilen, summe = 0;
  try {
    const bestand = Object.fromEntries(angebote(true).map(a => [a.id, a]));
    if (SpreadsheetApp.getActive().getSheetByName(BLATT_PREISLISTE)) werte(BLATT_PREISLISTE).filter(p => p.artikel).forEach(p => {
      const id = 'PL:' + txt(p.artikel);
      bestand[id] = { id, artikel: txt(p.artikel), einheit: txt(p.einheit), gruppe: 'Direktverkauf' + (txt(p.kategorie) ? ' ' + txt(p.kategorie) : ''), preis: zahl(p.preis), preis_je: txt(p.preis_je) || 'kg',
        gewicht_kg: zahl(p.gewicht_kg), frei: Infinity };
    });
    const fehlt = wunsch.filter(w => !bestand[w.id] || bestand[w.id].frei < w.anzahl);
    if (fehlt.length) throw new Error('Nicht mehr in dieser Menge frei: ' + fehlt.map(w => bestand[w.id] ? `${bestand[w.id].artikel} (noch ${bestand[w.id].frei})` : w.id).join(', '));
    nr = 'ST-' + Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyMMdd') + '-H' + Math.random().toString(36).slice(2, 5).toUpperCase();
    const jetzt = new Date();
    zeilen = wunsch.map(w => {
      const a = bestand[w.id], preis = Math.round(stueckpreis(a) * w.anzahl * 100) / 100;
      summe += preis;
      return { zeitpunkt: jetzt, bestellnr: nr, artikel_id: a.id, artikel: `${a.artikel} (${a.einheit})`, gruppe: a.gruppe,
        anzahl: w.anzahl, preis_ca: preis, name, email, telefon: tel, nachricht: msg ? msg + ' [von Hand eingetragen]' : '[von Hand eingetragen]',
        status: 'bestätigt', einzelpreis: a.preis, preis_je: a.preis_je, anschrift };
    });
    const sh = blatt(BLATT_BESTELLUNGEN), h = kopf(sh), breite = sh.getLastColumn();
    const werteNeu = zeilen.map(z => { const r = new Array(breite).fill(''); for (const k in z) if (k in h) r[h[k]] = z[k]; return r; });
    sh.getRange(sh.getLastRow() + 1, 1, werteNeu.length, breite).setValues(werteNeu);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().remove('angebote'); } catch (err) {}
  if (d.mail && email) {
    const liste = zeilen.map(z => `• ${z.anzahl} × ${z.artikel} – ${z.gruppe} – ca. ${eur(z.preis_ca)}`).join('\n');
    const opts = { name: HOF.name }; if (HOF.antwortAn) opts.replyTo = HOF.antwortAn;
    try { sendeMail(email, `Deine Bestellung ${nr} – ${HOF.name}`, `Hallo ${name},\n\nvielen Dank für deine Bestellung! Folgendes haben wir für dich vorgemerkt:\n\n${liste}\n\n` +
      `Summe ca. ${eur(summe)}\n${HOF.zahlung}\n\nWir melden uns, sobald alles zum Abholen bereitliegt.\n\nViele Grüße\n${HOF.inhaber}`, opts); } catch (err) { console.error(err); }
  }
  return nr;
}

/* ======================= Archiv ======================= */
// Verschiebt Angebote mit aktiv = nein, deren Bestellungen alle abgeholt oder storniert sind, ins Blatt "Archiv"
function archivieren() {
  const ui = SpreadsheetApp.getUi();
  const sh = blatt(BLATT_ANGEBOTE), h = kopf(sh), v = sh.getDataRange().getValues();
  const best = {};
  werte(BLATT_BESTELLUNGEN).forEach(b => { const id = String(b.artikel_id); (best[id] = best[id] || []).push(b); });
  const formel = ['bestellt', 'noch_frei'];
  const spalten = Object.keys(h).sort((a, b) => h[a] - h[b]).filter(k => !formel.includes(k));
  const kandidaten = [], offen = [];
  v.forEach((r, i) => {
    if (!i || !r[h.id] || String(r[h.aktiv]).trim().toLowerCase() !== 'nein') return;
    const b = best[String(r[h.id])] || [];
    const nichtFertig = b.filter(x => !['abgeholt', 'storniert'].includes(String(x.status).toLowerCase()));
    if (nichtFertig.length) { offen.push(`${r[h.id]} ${r[h.artikel]} (${nichtFertig.length} offen)`); return; }
    kandidaten.push({ zeile: i + 1, r, verkauft: b.filter(x => String(x.status).toLowerCase() !== 'storniert').reduce((s, x) => s + (Number(x.anzahl) || 0), 0) });
  });
  if (!kandidaten.length) return ui.alert('Nichts zu archivieren',
    'Archiviert werden Angebote mit aktiv = nein, bei denen alle Bestellungen abgeholt oder storniert sind.' + (offen.length ? '\n\nNoch offen:\n• ' + offen.join('\n• ') : ''), ui.ButtonSet.OK);
  if (ui.alert('Archivieren?', `${kandidaten.length} Angebot(e) ins Blatt „Archiv“ verschieben:\n\n• ` + kandidaten.map(k => `${k.r[h.id]} ${k.r[h.artikel]} – verkauft: ${k.verkauft}`).join('\n• ') +
      (offen.length ? '\n\nBleiben stehen (Bestellungen noch offen):\n• ' + offen.join('\n• ') : ''), ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  const ar = blatt(BLATT_ARCHIV), kopfArchiv = spalten.concat(['verkauft', 'archiviert_am']);
  if (ar.getLastRow() === 0) { ar.appendRow(kopfArchiv); ar.setFrozenRows(1); ar.getRange(1, 1, 1, kopfArchiv.length).setFontWeight('bold').setBackground('#e9c77b'); }
  const ha = kopf(ar), heute = new Date();
  const neu = kandidaten.map(k => { const r = new Array(ar.getLastColumn()).fill('');
    spalten.forEach(s => { if (s in ha) r[ha[s]] = k.r[h[s]]; }); if ('verkauft' in ha) r[ha.verkauft] = k.verkauft; if ('archiviert_am' in ha) r[ha.archiviert_am] = heute; return r; });
  ar.getRange(ar.getLastRow() + 1, 1, neu.length, neu[0].length).setValues(neu);
  kandidaten.map(k => k.zeile).sort((a, b) => b - a).forEach(z => sh.deleteRow(z));
  try { CacheService.getScriptCache().remove('angebote'); } catch (err) {}
  ui.alert('Erledigt', `${kandidaten.length} Angebot(e) archiviert.`, ui.ButtonSet.OK);
}

/* ======================= Rechnung berechnen & senden ======================= */
// opts.renr: genau diese (schon gestellte) Rechnung neu berechnen · opts.nurGewogen: Teilrechnung nur für fertig gewogene Positionen
function berechne(nr, opts) {
  opts = opts || {};
  ladeEinstellungen();
  const B = bestellungen();
  const preise = Object.fromEntries(werte(BLATT_ANGEBOTE).map(a => [String(a.id), a]));
  const plKat = {};
  if (SpreadsheetApp.getActive().getSheetByName(BLATT_PREISLISTE)) werte(BLATT_PREISLISTE).forEach(p => { if (p.artikel) plKat['PL:' + txt(p.artikel)] = txt(p.kategorie); });
  const alle = B.rows.filter(x => String(x.v.bestellnr) === nr && !istStorniert(x.v));
  if (!alle.length) throw new Error('Bestellung ' + nr + ' nicht gefunden.');
  const ungewogen = x => String(x.v.preis_je || (preise[String(x.v.artikel_id)] || {}).preis_je || '').toLowerCase() === 'kg' && !zahl(x.v.gewicht_tatsaechlich_kg);
  let pos = opts.renr ? alle.filter(x => String(x.v.rechnung_nr) === opts.renr) : alle.filter(x => !x.v.rechnung_nr);
  if (!pos.length) { const letzte = alle.map(x => String(x.v.rechnung_nr)).sort().pop(); pos = alle.filter(x => String(x.v.rechnung_nr) === letzte); }
  let rest = [];
  if (opts.nurGewogen && !opts.renr) { rest = pos.filter(ungewogen); pos = pos.filter(x => !ungewogen(x)); }
  if (!pos.length) throw new Error('Bei Bestellung ' + nr + ' ist noch keine Position fertig gewogen.');
  const fehlend = [];
  const zeilen = pos.map(x => {
    const v = x.v, a = preise[String(v.artikel_id)] || {};
    const preis = zahl(v.einzelpreis) || zahl(a.preis);
    const je = String(v.preis_je || a.preis_je || 'Stück');
    const anzahl = zahl(v.anzahl), kg = zahl(v.gewicht_tatsaechlich_kg), proKg = je.toLowerCase() === 'kg';
    if (proKg && !kg) fehlend.push(`${v.artikel} (Zeile ${x.r})`);
    const betrag = Math.round((proKg ? kg * preis : anzahl * preis) * 100) / 100;
    const kat = String(a.kategorie || plKat[String(v.artikel_id)] || '').toLowerCase();
    // Schnaps erkennt man an der Kategorie oder am Verkauf pro Flasche
    const ust = (kat === 'schnaps' || je.toLowerCase() === 'flasche') ? HOF.ust.schnaps : HOF.ust.standard;
    return { r: x.r, artikel: String(v.artikel), gruppe: String(v.gruppe), anzahl, kg, preis, je, proKg, betrag, ust };
  });
  const v0 = pos[0].v;
  const frueher = [...new Set(alle.map(x => String(x.v.rechnung_nr || '')).filter(n => n && n !== String(v0.rechnung_nr || '')))];
  // Mitarbeiterrabatt: Prozentwert in Spalte "rabatt_prozent" bei einer beliebigen Zeile der Bestellung
  const rabatt = Math.min(100, Math.max(0, ...pos.map(x => zahl(x.v.rabatt_prozent))));
  zeilen.forEach(z => { z.rabatt = Math.round(z.betrag * rabatt) / 100; z.endbetrag = Math.round((z.betrag - z.rabatt) * 100) / 100; });
  const steuern = {};
  zeilen.forEach(z => { steuern[z.ust] = (steuern[z.ust] || 0) + z.endbetrag; });
  const saetze = Object.keys(steuern).map(Number).sort((a, b) => a - b).map(satz => {
    const brutto = Math.round(steuern[satz] * 100) / 100, netto = Math.round(brutto / (1 + satz / 100) * 100) / 100;
    return { satz, brutto, netto, steuer: Math.round((brutto - netto) * 100) / 100 };
  });
  const zwischensumme = zeilen.reduce((s, z) => s + z.betrag, 0), rabattSumme = zeilen.reduce((s, z) => s + z.rabatt, 0);
  return { nr, zeilen, fehlend, saetze, teil: rest.length > 0 || frueher.length > 0, rest: rest.map(x => `${zahl(x.v.anzahl) || 1} × ${x.v.artikel}`), frueher, rabatt, rabattSumme, zwischensumme, summe: zeilen.reduce((s, z) => s + z.endbetrag, 0), renr: String(v0.rechnung_nr || ''),
    kunde: { name: String(v0.name), email: String(v0.email), telefon: String(v0.telefon || ''),
      anschrift: String((alle.find(x => String(x.v.anschrift || '').trim()) || { v: {} }).v.anschrift || '').trim() }, B };
}

function sende(r, abholung) {
  ladeEinstellungen();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (!r.renr) r.renr = naechsteRechnungsnr();
    const heute = new Date();
    const html = rechnungHtml(r, r.renr, heute, abholung);
    const pdf = Utilities.newBlob(html, 'text/html', r.renr + '.html').getAs('application/pdf').setName(`Rechnung ${r.renr}.pdf`);
    ordner().createFile(pdf);
    const opts = { name: HOF.name, htmlBody: mailHtml(r, abholung), attachments: [pdf] };
    if (HOF.antwortAn) opts.replyTo = HOF.antwortAn;
    if (/@/.test(r.kunde.email)) sendeMail(r.kunde.email, `${r.teil ? 'Ein Teil deiner Bestellung' : 'Deine Bestellung'} ist abholbereit – Abholung ${abholung}`, mailText(r, abholung), opts);
    const sh = r.B.sh, h = r.B.h;
    r.zeilen.forEach(z => {
      sh.getRange(z.r, h.betrag + 1).setValue(z.endbetrag);
      sh.getRange(z.r, h.einzelpreis + 1).setValue(z.preis);
      sh.getRange(z.r, h.preis_je + 1).setValue(z.je);
      sh.getRange(z.r, h.rechnung_nr + 1).setValue(r.renr);
      sh.getRange(z.r, h.rechnung_am + 1).setValue(heute);
      sh.getRange(z.r, h.status + 1).setValue(String(sh.getRange(z.r, h.status + 1).getValue()) === 'abgeholt' ? 'abgeholt' : 'abholbereit');
    });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}

function naechsteRechnungsnr() {
  // Datum + Zähler pro Tag, z. B. RE-261211-01 – einmalig, verrät aber nicht, wie viele Rechnungen es im Jahr gibt
  const p = PropertiesService.getScriptProperties(), tag = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyMMdd');
  const key = 'rechnung_tag_' + tag, n = Number(p.getProperty(key) || 0) + 1;
  p.setProperty(key, String(n));
  return `${HOF.rechnungsPraefix}-${tag}-${String(n).padStart(2, '0')}`;
}

function rechnungHtml(r, renr, datum, abholung) {
  const e = esc, d = Utilities.formatDate(datum, 'Europe/Berlin', 'dd.MM.yyyy');
  let logo = '';
  try { logo = `<img src="data:image/png;base64,${Utilities.base64Encode(UrlFetchApp.fetch(HOF.logoUrl).getBlob().getBytes())}" style="width:110px;height:110px">`; } catch (err) {}
  const bank = HOF.bank.iban ? `<p>Bankverbindung: ${e(HOF.bank.inhaber)} · IBAN ${e(HOF.bank.iban)}${HOF.bank.bic ? ' · BIC ' + e(HOF.bank.bic) : ''}<br>Verwendungszweck: ${e(renr)}</p>` : '';
  const rows = r.zeilen.map(z => `<tr><td>${e(z.artikel)}<br><span style="color:#5b6a5f;font-size:11px">${e(z.gruppe)}</span></td>
    <td class="n">${z.anzahl}</td><td class="n">${z.proKg ? kgFmt(z.kg) : '–'}</td>
    <td class="n">${eur(z.preis)} / ${e(z.je)}</td><td class="n">${pct(z.ust)}</td><td class="n">${eur(z.betrag)}</td></tr>`).join('');
  const rabattZeilen = r.rabatt ? `<tr class="st"><td colspan="5">Zwischensumme</td><td class="n">${eur(r.zwischensumme)}</td></tr>
    <tr class="st"><td colspan="5"><b>Mitarbeiterrabatt ${pct(r.rabatt)}</b></td><td class="n"><b>− ${eur(r.rabattSumme)}</b></td></tr>` : '';
  const steuerZeilen = r.saetze.map(s => `<tr class="st"><td colspan="5">Nettobetrag ${pct(s.satz)}</td><td class="n">${eur(s.netto)}</td></tr>
    <tr class="st"><td colspan="5">Umsatzsteuer ${pct(s.satz)} (Durchschnittssatz § 24 UStG)</td><td class="n">${eur(s.steuer)}</td></tr>`).join('');
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
    body{font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#1b2a21;margin:36px}
    h1{font-family:Georgia,serif;font-size:26px;margin:24px 0 4px} table{width:100%;border-collapse:collapse;margin:18px 0}
    th{text-align:left;border-bottom:2px solid #1f3a2b;padding:6px 4px;font-size:12px} td{border-bottom:1px solid #ddd;padding:7px 4px;vertical-align:top}
    .n{text-align:right;white-space:nowrap} .sum td{border-top:2px solid #1f3a2b;border-bottom:0;font-weight:bold;font-size:15px}
    .st td{border-bottom:0;padding:3px 4px;font-size:12px;color:#3b4a40} .box{background:#f6efdc;padding:12px 14px;border-radius:6px} .klein{font-size:11px;color:#5b6a5f}
  </style></head><body>
    <table style="margin:0"><tr><td style="border:0">${logo}</td><td style="border:0;text-align:right;font-size:12px">
      <b>${e(HOF.name)}</b><br>${e(HOF.inhaber)}<br>${HOF.adresse.map(e).join('<br>')}<br>${e(HOF.email)}${HOF.steuernummer ? '<br>Steuernummer: ' + e(HOF.steuernummer) : ''}</td></tr></table>
    <p style="margin-top:24px">${e(r.kunde.name)}${r.kunde.anschrift ? '<br>' + r.kunde.anschrift.split(/\r?\n|,\s*(?=\d{5})/).map(e).join('<br>') : ''}${r.kunde.email && r.kunde.email.includes('@') ? '<br><span class="klein">' + e(r.kunde.email) + '</span>' : ''}</p>
    <h1>${r.teil ? 'Teilrechnung' : 'Rechnung'}</h1>
    <p>Rechnungsnummer: <b>${e(renr)}</b> · Rechnungsdatum: ${d} · Bestellung: ${e(r.nr)}<br>Leistungsdatum: ${d}</p>
    <table><tr><th>Artikel</th><th class="n">Anzahl</th><th class="n">Gewicht</th><th class="n">Preis (brutto)</th><th class="n">USt</th><th class="n">Betrag</th></tr>
      ${rows}${rabattZeilen}${steuerZeilen}<tr class="sum"><td colspan="5">Gesamtbetrag (brutto)</td><td class="n">${eur(r.summe)}</td></tr></table>
    ${r.rest && r.rest.length ? `<p class="klein">Noch offen aus dieser Bestellung (folgt mit eigener Rechnung): ${r.rest.map(e).join(', ')}</p>` : ''}
    <p class="klein">${e(HOF.steuerhinweis)}</p>
    <div class="box"><b>Abholung:</b> ${e(abholung)}<br>${e(HOF.abholort)}<br><br>${e(HOF.zahlung)}</div>
    ${bank}
    <p>Vielen Dank für deinen Einkauf!<br>${e(HOF.inhaber)}</p>
  </body></html>`;
}

function mailText(r, abholung) {
  return `Hallo ${r.kunde.name},\n\n${r.teil ? `ein Teil deiner Bestellung ${r.nr} ist fertig:` : `deine Bestellung ${r.nr} ist fertig und kann abgeholt werden!`}\n\n` +
    r.zeilen.map(z => `• ${z.anzahl} × ${z.artikel}${z.proKg ? ` – ${kgFmt(z.kg)}` : ''} – ${eur(z.betrag)}`).join('\n') +
    (r.rabatt ? `\n\nZwischensumme: ${eur(r.zwischensumme)}\nMitarbeiterrabatt ${pct(r.rabatt)}: − ${eur(r.rabattSumme)}` : '') +
    `\n\nGesamt: ${eur(r.summe)} (inkl. Umsatzsteuer nach § 24 UStG)\n\nAbholung: ${abholung}\n${HOF.abholort}\n\n${HOF.zahlung}${r.rest && r.rest.length ? `\n\nNoch offen (bekommst du später extra abgerechnet): ${r.rest.join(', ')}` : ''}\n\nDie Rechnung ${r.renr} hängt als PDF an.\n\nViele Grüße\n${HOF.inhaber}\n${HOF.name}`;
}

function mailHtml(r, abholung) {
  const e = esc;
  return `<div style="font-family:Arial,sans-serif;font-size:15px;color:#1b2a21;max-width:560px">
    <p>Hallo ${e(r.kunde.name)},</p><p><b>${r.teil ? `ein Teil deiner Bestellung ${e(r.nr)} ist fertig:` : `deine Bestellung ${e(r.nr)} ist fertig und kann abgeholt werden!`}</b></p>
    <table style="border-collapse:collapse;width:100%">${r.zeilen.map(z => `<tr><td style="padding:4px 0;border-bottom:1px solid #eee">${z.anzahl} × ${e(z.artikel)}${z.proKg ? ` <span style="color:#5b6a5f">(${kgFmt(z.kg)})</span>` : ''}</td>
      <td style="text-align:right;white-space:nowrap;border-bottom:1px solid #eee">${eur(z.betrag)}</td></tr>`).join('')}
      ${r.rabatt ? `<tr><td style="padding:4px 0;color:#3d7a52">Mitarbeiterrabatt ${pct(r.rabatt)}</td><td style="text-align:right;white-space:nowrap;color:#3d7a52">− ${eur(r.rabattSumme)}</td></tr>` : ''}
      <tr><td style="padding:6px 0"><b>Gesamt</b> <span style="color:#5b6a5f;font-size:13px">inkl. USt.</span></td><td style="text-align:right"><b>${eur(r.summe)}</b></td></tr></table>
    <p style="background:#f6efdc;padding:12px;border-radius:6px"><b>Abholung:</b> ${e(abholung)}<br>${e(HOF.abholort)}<br><br>${e(HOF.zahlung)}</p>
    ${r.rest && r.rest.length ? `<p style="color:#5b6a5f;font-size:13px">Noch offen (bekommst du später extra abgerechnet): ${r.rest.map(e).join(', ')}</p>` : ''}
    <p>Die Rechnung ${e(r.renr)} hängt als PDF an.</p><p>Viele Grüße<br>${e(HOF.inhaber)}<br>${e(HOF.name)}</p></div>`;
}

function frageAbholung() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Abholtermin', 'Wann kann abgeholt werden? (z. B. „Samstag, 23.01., 10–12 Uhr“)', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK || !a.getResponseText().trim()) return null;
  return a.getResponseText().trim();
}

function markierteRenr() {
  const sh = SpreadsheetApp.getActiveSheet(), h = kopf(sh), row = sh.getActiveRange().getRow();
  return row > 1 && h.rechnung_nr !== undefined ? String(sh.getRange(row, h.rechnung_nr + 1).getValue() || '') : '';
}

function markierteNr() {
  const ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== BLATT_BESTELLUNGEN) { ui.alert('Bitte im Blatt „Bestellungen“ eine Zeile der gewünschten Bestellung anklicken.'); return null; }
  const row = sh.getActiveRange().getRow(), h = kopf(sh);
  const nr = row > 1 ? String(sh.getRange(row, h.bestellnr + 1).getValue()) : '';
  if (!nr) { ui.alert('In der markierten Zeile steht keine Bestellnummer.'); return null; }
  return nr;
}

function ordner() {
  const it = DriveApp.getFoldersByName(HOF.ordner);
  return it.hasNext() ? it.next() : DriveApp.createFolder(HOF.ordner);
}

/* ======================= Newsletter ======================= */
function abonnieren(d) {
  ladeEinstellungen();
  const email = clean(d.email, 150).toLowerCase(), name = clean(d.name, 100);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'Bitte eine gültige E-Mail-Adresse angeben.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let token, schonAktiv = false, neuAngemeldet = false;
  try {
    const sh = blatt(BLATT_NEWSLETTER), h = kopf(sh), v = sh.getDataRange().getValues();
    const i = v.findIndex((r, k) => k > 0 && String(r[h.email]).toLowerCase() === email);
    if (i > 0 && v[i][h.status] === 'aktiv') schonAktiv = true;
    else if (i > 0) {
      token = String(v[i][h.token]);
      sh.getRange(i + 1, h.status + 1).setValue('offen');
    } else {
      token = Utilities.getUuid();
      const r = new Array(sh.getLastColumn()).fill('');
      Object.entries({ email, name, status: 'offen', angemeldet_am: new Date(), token }).forEach(([k, x]) => r[h[k]] = x);
      sh.appendRow(r);
      neuAngemeldet = true;
    }
  } finally { lock.releaseLock(); }
  if (neuAngemeldet) zaehle('newsletter_anmeldungen');
  if (!schonAktiv) {
    const link = HOF.webseite + 'newsletter.html?aktion=bestaetigen&token=' + token;
    sendeMail(email, `Bitte Newsletter bestätigen – ${HOF.name}`,
      `Hallo${name ? ' ' + name : ''},\n\nbitte bestätige deine Anmeldung zum Newsletter von ${HOF.name} mit diesem Link:\n\n${link}\n\n` +
      `Wir schreiben dir nur, wenn es neue Ware zum Vorbestellen gibt. Abmelden geht jederzeit über den Link in jeder Mail.\n\n` +
      `Falls du dich nicht angemeldet hast, ignoriere diese Mail einfach.\n\nViele Grüße\n${HOF.inhaber}`, { name: HOF.name });
  }
  return { ok: true };
}

function aboStatus(token, status) {
  if (!token) return false;
  const sh = blatt(BLATT_NEWSLETTER), h = kopf(sh), v = sh.getDataRange().getValues();
  const i = v.findIndex((r, k) => k > 0 && String(r[h.token]) === String(token));
  if (i < 1) return false;
  if (status === 'aktiv' && v[i][h.status] === 'abgemeldet') return false;
  sh.getRange(i + 1, h.status + 1).setValue(status);
  if (status === 'aktiv') sh.getRange(i + 1, h.bestaetigt_am + 1).setValue(new Date());
  return true;
}

function newsletterNeu() {
  const sh = blatt(BLATT_ANGEBOTE), h = kopf(sh), v = sh.getDataRange().getValues();
  const frei = Object.fromEntries(angebote().map(a => [a.id, a]));
  const neu = [];
  v.forEach((r, i) => { if (i && r[h.id] && !r[h.newsletter_gesendet] && frei[String(r[h.id])] && frei[String(r[h.id])].frei > 0) neu.push({ zeile: i + 1, a: frei[String(r[h.id])] }); });
  return { sh, h, neu };
}

// Schickt genau den Newsletter, der beim echten Versand rausgehen würde – nur an euch, ohne etwas als "gesendet" zu markieren
function newsletterTest() {
  ladeEinstellungen();
  const ui = SpreadsheetApp.getUi();
  const { neu } = newsletterNeu();
  if (!neu.length) return ui.alert('Nichts Neues', 'Alle aktiven Angebote mit freier Menge waren schon im Newsletter – der Test wäre leer.', ui.ButtonSet.OK);
  const an = (HOF.newsletterTest || HOF.benachrichtigen || Session.getEffectiveUser().getEmail()).split(/[,;\s]+/).filter(x => x.includes('@'));
  const gruppen = [...new Set(neu.map(n => n.a.gruppe))];
  const betreff = `[TEST] Neu zum Vorbestellen: ${gruppen.join(', ')} – ${HOF.name}`;
  const ab = HOF.webseite + 'newsletter.html?aktion=abmelden&token=TEST';
  an.forEach(m => sendeMail(m, betreff, newsletterText(neu, { name: 'Test' }, ab),
    { name: HOF.name, htmlBody: newsletterHtml(neu, { name: 'Test' }, ab), replyTo: HOF.antwortAn || HOF.email }));
  ui.alert('Test verschickt', `Test-Newsletter (${neu.length} Artikel) ging an:\n${an.join('\n')}\n\nEs wurde nichts als gesendet markiert. Der Abmeldelink im Test funktioniert absichtlich nicht.`, ui.ButtonSet.OK);
}

function newsletterSenden() {
  ladeEinstellungen();
  const ui = SpreadsheetApp.getUi();
  const { sh, h, neu } = newsletterNeu();
  if (!neu.length) return ui.alert('Nichts Neues', 'Alle aktiven Angebote mit freier Menge waren schon im Newsletter.', ui.ButtonSet.OK);
  const abos = werte(BLATT_NEWSLETTER).filter(x => x.status === 'aktiv' && x.email);
  if (!abos.length) return ui.alert('Keine Abonnenten', 'Es gibt noch keine bestätigten Newsletter-Abonnenten.', ui.ButtonSet.OK);
  const rest = MailApp.getRemainingDailyQuota();
  const gruppen = [...new Set(neu.map(n => n.a.gruppe))];
  if (ui.alert('Newsletter verschicken?', `Neu dabei: ${gruppen.join(', ')} (${neu.length} Artikel)\n\nEmpfänger: ${abos.length} Abonnenten` +
      (abos.length > rest ? `\n\nAchtung: Heute können nur noch ${rest} Mails verschickt werden. Der Rest bekommt keine Mail – lieber morgen senden.` : ''), ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  const betreff = `Neu zum Vorbestellen: ${gruppen.join(', ')} – ${HOF.name}`;
  let gesendet = 0;
  abos.slice(0, rest).forEach(x => {
    const ab = HOF.webseite + 'newsletter.html?aktion=abmelden&token=' + x.token;
    try { sendeMail(String(x.email), betreff, newsletterText(neu, x, ab), { name: HOF.name, htmlBody: newsletterHtml(neu, x, ab), replyTo: HOF.antwortAn || HOF.email }); gesendet++; }
    catch (err) { console.error(err); }
  });
  const heute = new Date();
  neu.forEach(n => sh.getRange(n.zeile, h.newsletter_gesendet + 1).setValue(heute));
  ui.alert('Verschickt', `Newsletter ging an ${gesendet} Abonnenten.`, ui.ButtonSet.OK);
}

function newsletterGruppen(neu) {
  const g = {};
  neu.forEach(n => (g[n.a.gruppe] = g[n.a.gruppe] || []).push(n.a));
  return Object.entries(g);
}
function preisText(a) { return `${eur(a.preis)} / ${a.preis_je}`; }

function newsletterText(neu, x, ab) {
  return `Hallo${x.name ? ' ' + x.name : ''},\n\nbei uns gibt es wieder etwas Neues zum Vorbestellen:\n\n` +
    newsletterGruppen(neu).map(([g, as]) => `${g}${as[0].abholung ? ' – Abholung ' + as[0].abholung : ''}\n` +
      as.map(a => `• ${a.artikel} (${a.einheit}) – ${preisText(a)} – noch ${a.frei} verfügbar`).join('\n')).join('\n\n') +
    `\n\nJetzt reservieren: ${HOF.webseite}\n\nViele Grüße\n${HOF.inhaber}\n${HOF.name}\n\nKeine Mails mehr? Hier abmelden: ${ab}`;
}

function newsletterHtml(neu, x, ab) {
  const e = esc;
  return `<div style="font-family:Arial,sans-serif;font-size:15px;color:#1b2a21;max-width:560px">
    <p>Hallo${x.name ? ' ' + e(x.name) : ''},</p><p>bei uns gibt es wieder etwas Neues zum Vorbestellen:</p>
    ${newsletterGruppen(neu).map(([g, as]) => `<h3 style="font-family:Georgia,serif;margin:18px 0 2px">${e(g)}</h3>
      <p style="margin:0 0 6px;color:#5b6a5f;font-size:13px">${as[0].gruppe_info ? e(as[0].gruppe_info) + ' · ' : ''}${as[0].abholung ? 'Abholung ' + e(as[0].abholung) : ''}</p>
      <table style="border-collapse:collapse;width:100%">${as.map(a => `<tr><td style="padding:5px 0;border-bottom:1px solid #eee">${e(a.artikel)} <span style="color:#5b6a5f;font-size:13px">(${e(a.einheit)})</span></td>
        <td style="text-align:right;white-space:nowrap;border-bottom:1px solid #eee">${e(preisText(a))}</td>
        <td style="text-align:right;white-space:nowrap;border-bottom:1px solid #eee;color:#3d7a52;font-size:13px;padding-left:10px">noch ${a.frei}</td></tr>`).join('')}</table>`).join('')}
    <p style="margin:24px 0"><a href="${e(HOF.webseite)}" style="background:#c8332b;color:#fff;padding:12px 22px;border-radius:8px;text-decoration:none;font-weight:bold">Jetzt reservieren</a></p>
    <p>Viele Grüße<br>${e(HOF.inhaber)}<br>${e(HOF.name)}</p>
    <p style="font-size:12px;color:#5b6a5f">Du bekommst diese Mail, weil du den Newsletter von ${e(HOF.name)} abonniert hast. <a href="${e(ab)}" style="color:#5b6a5f">Abmelden</a></p></div>`;
}

function seite(text) {
  return HtmlService.createHtmlOutput(`<div style="font-family:Arial,sans-serif;max-width:480px;margin:60px auto;padding:24px;text-align:center;color:#1b2a21">
    <h2 style="font-family:Georgia,serif">${esc(HOF.name)}</h2><p style="font-size:17px">${esc(text)}</p>
    <p><a href="${esc(HOF.webseite)}" style="color:#c8332b">Zur Webseite</a></p></div>`).setTitle(HOF.name);
}

/* ======================= Webseite: Angebote laden ======================= */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.format === 'json' && (p.action === 'bestaetigen' || p.action === 'abmelden'))
    return json({ ok: aboStatus(p.token, p.action === 'bestaetigen' ? 'aktiv' : 'abgemeldet') });
  if (p.action === 'bestaetigen') return seite(aboStatus(p.token, 'aktiv') ? 'Danke! Dein Newsletter-Abo ist bestätigt. Wir melden uns, sobald es wieder etwas Neues gibt.' : 'Dieser Link ist ungültig oder schon verwendet.');
  if (p.action === 'abmelden') return seite(aboStatus(p.token, 'abgemeldet') ? 'Du bist vom Newsletter abgemeldet und bekommst keine Mails mehr von uns.' : 'Dieser Link ist ungültig.');
  zaehle('seitenaufrufe');
  const cache = CacheService.getScriptCache();
  let out = cache.get('angebote');
  if (!out) { ladeEinstellungen(); out = JSON.stringify({ ok: true, items: angebote(), info: { paypal: HOF.paypal || '' } }); try { cache.put('angebote', out, 30); } catch (err) {} }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

/* ======================= Webseite: Reservierung senden ======================= */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'Ungültige Anfrage.' }); }
  if (d.website) return json({ ok: true, nr: 'OK' });                      // Spam-Falle
  if (d.action === 'abo') return json(abonnieren(d));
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
      return { zeitpunkt: jetzt, bestellnr: nr, artikel_id: a.id, artikel: `${a.artikel} (${a.einheit})`, gruppe: a.gruppe,
        anzahl: w.anzahl, preis_ca: preis, name, email, telefon: tel, nachricht: msg, status: 'neu',
        einzelpreis: a.preis, preis_je: a.preis_je };
    });
    const sh = blatt(BLATT_BESTELLUNGEN), h = kopf(sh), breite = sh.getLastColumn();
    const werteNeu = zeilen.map(z => { const r = new Array(breite).fill(''); for (const k in z) if (k in h) r[h[k]] = z[k]; return r; });
    sh.getRange(sh.getLastRow() + 1, 1, werteNeu.length, breite).setValues(werteNeu);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  try { reservierungsMails(nr, name, email, tel, msg, zeilen, summe); } catch (err) { console.error(err); }
  if (d.newsletter === true) { try { abonnieren({ email, name }); } catch (err) { console.error(err); } }
  try { CacheService.getScriptCache().remove('angebote'); } catch (err) {}
  zaehle('reservierungen');
  return json({ ok: true, nr: nr, summe: summe });
}

/* ---------- Angebote + freie Mengen berechnen ---------- */
function angebote(alle) {
  const reserviert = {};
  werte(BLATT_BESTELLUNGEN).forEach(b => {
    if (istStorniert(b)) return;
    reserviert[b.artikel_id] = (reserviert[b.artikel_id] || 0) + Number(b.anzahl || 0);
  });
  // Preisliste: leere Felder (einheit, gewicht_kg, preis, preis_je) im Blatt Angebote werden von dort übernommen
  const liste = {};
  if (SpreadsheetApp.getActive().getSheetByName(BLATT_PREISLISTE))
    werte(BLATT_PREISLISTE).forEach(p => { if (p.artikel) liste[txt(p.artikel).toLowerCase()] = p; });
  const leer = v => v === '' || v === null || v === undefined;
  return werte(BLATT_ANGEBOTE)
    .filter(a => a.id && (alle || !/^(nein|no|0|false|intern)$/i.test(String(a.aktiv).trim())))
    .map(a => {
      const p = liste[txt(a.artikel).toLowerCase()];
      if (p) ['einheit', 'gewicht_kg', 'preis', 'preis_je'].forEach(k => { if (leer(a[k]) && !leer(p[k])) a[k] = p[k]; });
      const gesamt = Number(a.anzahl_gesamt) || 0;
      const frei = Math.max(0, gesamt - (Number(a.manuell_vergeben) || 0) - (reserviert[a.id] || 0));
      return {
        id: String(a.id), kategorie: String(a.kategorie).toLowerCase(), gruppe: txt(a.gruppe), gruppe_info: txt(a.gruppe_info),
        schlachtung: txt(a.schlachtung), abholung: txt(a.abholung), artikel: txt(a.artikel), einheit: txt(a.einheit),
        gewicht_kg: zahl(a.gewicht_kg), preis: zahl(a.preis), preis_je: txt(a.preis_je) || 'Stück', bild: txt(a.bild), aktiv: txt(a.aktiv).toLowerCase() || 'ja', gesamt: gesamt, frei: frei
      };
    });
}

// Mails immer auch als HTML senden: Reine Text-Mails bricht Gmail sonst mitten im Satz um.
function sendeMail(an, betreff, text, opts) {
  opts = Object.assign({}, opts || {});
  if (!opts.htmlBody) opts.htmlBody = '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;color:#1b2a21;max-width:560px">' +
    esc(text).replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" style="color:#c8332b">$1</a>').replace(/\n/g, '<br>') + '</div>';
  MailApp.sendEmail(an, betreff, text, opts);
}

function reservierungsMails(nr, name, email, tel, msg, zeilen, summe) {
  ladeEinstellungen();
  const liste = zeilen.map(z => `• ${z.anzahl} × ${z.artikel} – ${z.gruppe} – ca. ${eur(z.preis_ca)}`).join('\n');
  const opts = { name: HOF.name };
  if (HOF.antwortAn) opts.replyTo = HOF.antwortAn;
  sendeMail(email, `Deine Reservierung ${nr} – ${HOF.name}`,
    `Hallo ${name},\n\nvielen Dank für deine Reservierung! Folgendes haben wir für dich vorgemerkt:\n\n${liste}\n\n` +
    (zeilen.some(z => String(z.preis_je).toLowerCase() === 'kg')
      ? `Summe ca. ${eur(summe)} (abgerechnet wird nach tatsächlichem Gewicht).\n${HOF.zahlung}\n\nSobald alles fertig ist, schicken wir dir die Rechnung und den Abholtermin.`
      : `Summe: ${eur(summe)}\n${HOF.zahlung}\n\nWir melden uns, sobald deine Bestellung zum Abholen bereitliegt.`) +
    `\n\nViele Grüße\n${HOF.name}`, opts);
  const an = HOF.benachrichtigen || Session.getEffectiveUser().getEmail();
  if (an) sendeMail(an, `Neue Reservierung ${nr} von ${name}`,
    `${liste}\n\nSumme ca. ${eur(summe)}\n\nName: ${name}\nE-Mail: ${email}\nTelefon: ${tel}\nNachricht: ${msg}`);
}

/* ======================= Statistik: Zähler pro Tag ======================= */
// Zählt ohne Cookies und ohne personenbezogene Daten nur die Anzahl pro Tag.
// Schnell: zählt im Hintergrundspeicher des Scripts; ins Blatt "Statistik" wird stündlich geschrieben.
function zaehle(spalte) {
  try {
    const p = PropertiesService.getScriptProperties();
    const key = 'z|' + Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy') + '|' + spalte;
    p.setProperty(key, String((Number(p.getProperty(key)) || 0) + 1));
  } catch (err) { console.error(err); }
}

function statistikSchreiben() {
  const sh = SpreadsheetApp.getActive().getSheetByName(BLATT_STATISTIK);
  if (!sh) return;
  const p = PropertiesService.getScriptProperties(), alle = p.getProperties();
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy');
  const h = kopf(sh), breite = sh.getLastColumn();
  sh.getRange('A:A').setNumberFormat('@');            // Datum als Text, sonst wandelt Sheets es in ein Datum um
  // Eine Zeile pro Tag: doppelte Tage zusammenfassen (Werte sind Tagessummen → jeweils der größte gilt)
  const v = sh.getDataRange().getValues(), zeileVon = {}, weg = [];
  v.forEach((r, i) => {
    if (!i || r[h.datum] === '') return;
    const d = txt(r[h.datum]);
    if (zeileVon[d] === undefined) { zeileVon[d] = i; r[h.datum] = d; }
    else { const z = v[zeileVon[d]]; r.forEach((x, k) => { if (k !== h.datum) z[k] = Math.max(Number(z[k]) || 0, Number(x) || 0); }); weg.push(i + 1); }
  });
  // Zählerstände eintragen
  Object.keys(alle).filter(k => k.indexOf('z|') === 0).forEach(k => {
    const [, datum, spalte] = k.split('|');
    if (!(spalte in h)) return;
    if (zeileVon[datum] === undefined) { const neu = new Array(breite).fill(0); neu[h.datum] = datum; v.push(neu); zeileVon[datum] = v.length - 1; }
    const z = v[zeileVon[datum]]; z[h[spalte]] = Math.max(Number(z[h[spalte]]) || 0, Number(alle[k]) || 0);
    if (datum !== heute) p.deleteProperty(k);        // vergangene Tage sind fertig gezählt
  });
  // Blatt neu schreiben: Kopf + eine Zeile pro Tag, nach Datum sortiert
  const tag = d => d.split('.').reverse().join('');
  const zeilen = Object.keys(zeileVon).sort((a, b) => tag(a) < tag(b) ? -1 : 1).map(d => v[zeileVon[d]].slice(0, breite));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, breite).clearContent();
  if (zeilen.length) sh.getRange(2, 1, zeilen.length, breite).setValues(zeilen);
}

/* ======================= Einstellungen aus der Tabelle ======================= */
let EINSTELLUNGEN_GELADEN = false;
function ladeEinstellungen() {
  if (EINSTELLUNGEN_GELADEN) return;
  EINSTELLUNGEN_GELADEN = true;
  const sh = SpreadsheetApp.getActive().getSheetByName(BLATT_EINSTELLUNGEN);
  if (!sh || sh.getLastRow() < 2) return;
  const w = Object.fromEntries(sh.getDataRange().getValues().slice(1).map(r => [String(r[0]).trim(), String(r[1] ?? '').trim()]));
  HOF.steuernummer = w.steuernummer || '';
  HOF.bank = { iban: w.iban || '', bic: w.bic || '', inhaber: w.kontoinhaber || '' };
  HOF.antwortAn = w.antwort_an || '';
  HOF.benachrichtigen = w.benachrichtigen || '';
  HOF.newsletterTest = w.newsletter_test || '';
  HOF.paypal = w.paypal || '';
  if (HOF.paypal) HOF.zahlung = 'Bezahlt wird bei Abholung – bar oder per PayPal: ' + HOF.paypal;
  if (w.ust_standard) HOF.ust.standard = zahl(w.ust_standard);
  if (w.ust_schnaps) HOF.ust.schnaps = zahl(w.ust_schnaps);
}

/* ======================= Hilfsfunktionen ======================= */
function blatt(n) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(n) || ss.insertSheet(n); }
function kopf(sh) {
  const v = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
  return Object.fromEntries(v.map((x, i) => [String(x).trim().toLowerCase(), i]).filter(([k]) => k));
}
function werte(n) {
  const v = blatt(n).getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v.shift().map(x => String(x).trim().toLowerCase());
  return v.map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}
function bestellungen() {
  const sh = blatt(BLATT_BESTELLUNGEN), v = sh.getDataRange().getValues(), h = kopf(sh);
  const keys = Object.keys(h);
  return { sh, h, rows: v.slice(1).map((r, i) => ({ r: i + 2, v: Object.fromEntries(keys.map(k => [k, r[h[k]]])) })) };
}
function istStorniert(v) { return String(v.status || '').toLowerCase() === 'storniert'; }
function zahl(v) { const n = typeof v === 'number' ? v : parseFloat(String(v ?? '').replace(/\s|€|kg/gi, '').replace(',', '.')); return isNaN(n) ? 0 : n; }
function eur(n) { return n.toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ' €'; }
function pct(n) { return String(n).replace('.', ',') + ' %'; }
function kgFmt(n) { return n.toFixed(3).replace('.', ',') + ' kg'; }
function esc(v) { return String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function txt(v) { return Object.prototype.toString.call(v) === '[object Date]' ? Utilities.formatDate(v, 'Europe/Berlin', 'dd.MM.yyyy') : String(v ?? '').trim(); }
function clean(v, max) { return String(v ?? '').replace(/^[=+\-@]/, "'$&").trim().slice(0, max); }
function stueckpreis(a) { return a.preis_je.toLowerCase() === 'kg' && a.gewicht_kg ? a.preis * a.gewicht_kg : a.preis; }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
