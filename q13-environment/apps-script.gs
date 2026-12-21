/**
 * Q13 Environment – Abgaben-Sammler für das Google Sheet
 * 1. Im Google Sheet: Erweiterungen → Apps Script → diesen Code einfügen → Speichern.
 * 2. Oben die Funktion "setup" auswählen → Ausführen (einmal Zugriff erlauben).
 * 3. Bereitstellen → Neue Bereitstellung → Typ "Web-App"
 *    Ausführen als: Ich · Zugriff: Jeder → Bereitstellen → Web-App-URL kopieren.
 */
const ABGABEN = 'Abgaben';
const UEBERSICHT = 'Übersicht';

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABGABEN) || setup();
  sh.appendRow([new Date(), String(d.name || '').trim(), d.listening, d.vocab, d.reading,
                d.sorting, d.gaps, d.total, d.max, d.opinion, JSON.stringify(d.answers || {})]);
  return ContentService.createTextOutput('ok');
}

function doGet() {
  return ContentService.createTextOutput('Q13 Environment – Abgabe-Endpunkt läuft.');
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let a = ss.getSheetByName(ABGABEN);
  if (!a) {
    a = ss.getSheets()[0].getName() === 'Tabellenblatt1' || ss.getSheets()[0].getName() === 'Sheet1'
      ? ss.getSheets()[0].setName(ABGABEN) : ss.insertSheet(ABGABEN);
  }
  a.getRange(1, 1, 1, 11).setValues([['Zeitpunkt', 'Name', 'Listening (15)', 'Vocab (6)', 'Reading (8)',
    'Problem/Solution (8)', 'Summary (8)', 'Gesamt', 'Max', 'Opinion', 'Antworten (Rohdaten)']]).setFontWeight('bold');
  a.setFrozenRows(1);
  a.setColumnWidth(10, 420);

  let u = ss.getSheetByName(UEBERSICHT) || ss.insertSheet(UEBERSICHT, 0);
  u.getRange('A1:D1').setValues([['Klassenliste (Vor- und Nachname eintragen)', 'Status', 'Letzte Punktzahl (von 45)', 'Anzahl Abgaben']]).setFontWeight('bold');
  u.setFrozenRows(1);
  u.setColumnWidth(1, 300);
  const f = [];
  for (let r = 2; r <= 41; r++) {
    f.push([
      `=IF(A${r}="","",IF(COUNTIF(${ABGABEN}!B:B,A${r})>0,"✅ erledigt","❌ offen"))`,
      `=IF(OR(A${r}="",COUNTIF(${ABGABEN}!B:B,A${r})=0),"",INDEX(FILTER(${ABGABEN}!H:H,${ABGABEN}!B:B=A${r}),COUNTIF(${ABGABEN}!B:B,A${r})))`,
      `=IF(A${r}="","",COUNTIF(${ABGABEN}!B:B,A${r}))`
    ]);
  }
  u.getRange(2, 2, f.length, 3).setFormulas(f);
  return a;
}
