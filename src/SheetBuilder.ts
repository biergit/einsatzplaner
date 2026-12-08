/// <reference path="ConfigTypes.ts" />

const SHEET_NAMES = {
  DOKUMENTATION: 'Dokumentation',
  SPIELER: 'Spieler',
  ABWESENHEITEN: 'Abwesenheiten',
  SAISON: 'Saison',
  AENDERUNGSLOG: 'Änderungslog',
} as const;

/** Bei Änderungen an der Dokumentation erhöhen — löst beim nächsten Öffnen ein Update aus. */
const DOKUMENTATION_VERSION = '2026-12-08-1';

function normalizeSheetName(name: string): string {
  return String(name || '').replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Stellt sicher, dass die erwarteten Sheets ihre kanonischen Namen haben.
 * Reagiert auf Groß-/Kleinschreibung, Leerzeichen und versehentlich
 * umbenannte Tabs (Erkennung über die Kopfzeile).
 */
function ensureCanonicalSheetNames(ss: GoogleAppsScript.Spreadsheet.Spreadsheet): void {
  const findLoose = (canonical: string): GoogleAppsScript.Spreadsheet.Sheet | null => {
    const exact = ss.getSheetByName(canonical);
    if (exact) return exact;
    const wanted = normalizeSheetName(canonical);
    return ss.getSheets().find(s => normalizeSheetName(s.getName()) === wanted) || null;
  };

  const headersOf = (sheet: GoogleAppsScript.Spreadsheet.Sheet): string[] => {
    const lastCol = Math.max(1, Math.min(sheet.getLastColumn(), 12));
    return sheet.getRange(1, 1, 1, lastCol).getValues()[0]
      .map(v => normalizeSheetName(String(v || '')));
  };

  const findByHeader = (canonical: string): GoogleAppsScript.Spreadsheet.Sheet | null => {
    const has = (headers: string[], ...required: string[]) =>
      required.every(r => headers.includes(normalizeSheetName(r)));

    for (const sheet of ss.getSheets()) {
      const name = sheet.getName();
      if (name.endsWith('-Backup')) continue;
      const headers = headersOf(sheet);

      if (canonical === SHEET_NAMES.SPIELER && has(headers, 'Name', 'Email', 'Rang')) return sheet;
      if (canonical === SHEET_NAMES.ABWESENHEITEN && has(headers, 'Spieler', 'Abwesenheit von', 'Abwesenheit bis')) return sheet;
      if (canonical === SHEET_NAMES.SAISON && has(headers, 'Datum', 'Wochentag', 'Gegner')) return sheet;
      if (canonical === SHEET_NAMES.AENDERUNGSLOG && has(headers, 'Zeitstempel', 'Bereich', 'Alter Wert')) return sheet;
      if (canonical === SHEET_NAMES.DOKUMENTATION && has(headers, 'Einsatzplaner – Dokumentation')) return sheet;
    }
    return null;
  };

  for (const canonical of Object.values(SHEET_NAMES)) {
    if (ss.getSheetByName(canonical)) continue;
    const match = findLoose(canonical) || findByHeader(canonical);
    if (!match) continue;
    const oldName = match.getName();
    try {
      match.setName(canonical);
      Logger.log(`ensureCanonicalSheetNames: "${oldName}" → "${canonical}"`);
    } catch (e) {
      Logger.log(`ensureCanonicalSheetNames: Umbenennen fehlgeschlagen — ${e}`);
    }
  }
}

const HEADER_COLOR = '#4A90D9';
const HEADER_FONT_COLOR = '#FFFFFF';
const STATUS_FINAL_COLOR = '#D9EAD3';
const STATUS_GEPLANT_COLOR = '#FCE5CD';
const ERSATZ_COLOR = '#FFF7E0';
const ABWESEN_COLOR = '#F4CCCC';

function getOrCreateSheet(name: string): GoogleAppsScript.Spreadsheet.Sheet {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existing = ss.getSheetByName(name);

  // Position merken und beim Neuanlegen wiederherstellen, damit ein
  // Neuaufbau (Dokumentation, Saison, kompletter Reset) die Tab-Reihenfolge
  // nicht verändert.
  const previousIndex = existing ? existing.getIndex() : null;
  if (existing) ss.deleteSheet(existing);

  if (previousIndex === null) return ss.insertSheet(name);

  const targetIndex = Math.max(0, Math.min(previousIndex - 1, ss.getSheets().length));
  return ss.insertSheet(name, targetIndex);
}

function formatHeader(sheet: GoogleAppsScript.Spreadsheet.Sheet, numCols: number): void {
  const range = sheet.getRange(1, 1, 1, numCols);
  range.setFontWeight('bold').setBackground(HEADER_COLOR).setFontColor(HEADER_FONT_COLOR).setHorizontalAlignment('center');
}

function buildDokumentationSheet(einstellungen: Einstellungen): GoogleAppsScript.Spreadsheet.Sheet {
  const sheet = getOrCreateSheet(SHEET_NAMES.DOKUMENTATION);
  sheet.setColumnWidth(1, 380); sheet.setColumnWidth(2, 480); sheet.setColumnWidth(3, 480);

  const format = einstellungen.spielformat;
  const wt = einstellungen.spieltage.map(d => TAGESNAMEN[d]).join(', ');

  const rows: string[][] = [
    ['EINSATZPLANER – DOKUMENTATION', '', ''],
    [`${einstellungen.teamName} – Saison ${einstellungen.saison}`, '', ''],
    ['', '', ''],
    ['SHEETS IM ÜBERBLICK', '', ''],
    ['Spieler', 'Stammdaten', 'Name, Email, Rang, Aufstellungsänderungen melden, Rolle. Namen und Reihenfolge bestimmen die Saison-Spalten (werden bei "Aufstellungen generieren" synchronisiert).'],
    ['Abwesenheiten', 'Von Spielern gepflegt', 'Spieler, Von, Bis, Kommentar, Validierungsmeldungen. Mehrere überlappende Abwesenheiten (z.B. Urlaub + Verletzung) sind erlaubt — die Kommentare werden mit Komma zusammengefügt: ✗ Urlaub, Verletzung'],
    ['Saison', 'Zentrale Übersicht, ein Tag pro Zeile', 'Datum, Wochentag, Gegner, Startzeit, Heim/Auswärts, Spieler-Spalten, Ersatz, Status, Kommentar, Validierungsmeldungen. Die Spieler-Spalten werden bei "Neue Halbserie starten" aus dem aktuellen Spieler-Sheet aufgebaut.'],
    ['Änderungslog', 'Automatisch (versteckt)', 'Protokolliert alle Änderungen. Snapshot-Diff für Abwesenheiten/Spieler (Cut+Paste wird erkannt). Saison-Änderungen werden zeilenweise (alte Zeile / neue Zeile) protokolliert.'],
    ['', '', ''],
    ['SPIELER-SPALTEN', '', ''],
    ['Aufstellungsänderungen melden', 'Checkbox', 'Bei gesetzter Checkbox: Über Aufstellungsänderungen der Mannschaft per E-Mail informieren.'],
    ['Rolle', 'Dropdown', '"Kapitän" erhält Änderungs-Mails immer (auch ohne Checkbox).'],
    ['', '', ''],
    ['SAISON-SPALTEN', '', ''],
    ['Datum', 'Vorausgefüllt', ''],
    ['Wochentag', 'Automatisch (Mo–So)', ''],
    ['Gegner', 'Vom Kapitän – macht Tag zum Spieltag', `Filter zeigt nur Spieltage (${wt}). Menü: Einsatzplaner → Spieltag-Filter setzen/entfernen`],
    ['Startzeit', 'Optional, z.B. 19:30', ''],
    ['Heim / Auswärts', 'Dropdown', ''],
    ['Pro Spieler', `Dropdown: ${ALLE_AUFSTELLUNGS_TYPEN.join(', ')}. ✗ = abwesend`, ''],
    ['Ersatzspieler 1–3', 'Freitext', 'Gastspieler, zählen als Einzel+Doppel'],
    ['Status', 'Geplant / Final', 'Bei Gegner-Eintrag automatisch Geplant. Orange = Geplant, Grün = Final.'],
    ['Kommentar', 'Freitext', 'Zusätzliche Infos für Spieler (Treffpunkt, Besonderheiten). In Änderungsmails enthalten.'],
    ['Validierungsmeldungen', 'Automatisch', `Mindestens ${format.einzel} Einzel + ${format.doppel} Doppel, max. 6 gesamt. Nicht per Mail.`],

    ['', '', ''],
    ['MENÜ', '', ''],
    ['Danger Zone → Sheet aus Konfiguration neu aufbauen', 'Alles löschen und aus der Deploy-Konfiguration neu bauen', 'Keine E-Mails. Achtung: Manuelle Änderungen (Spieler, Ränge, Saison-Zeitraum) gehen verloren.'],
    ['Daten exportieren', 'Exportiert alle Rohdaten als TSV/JSON per E-Mail', 'Versand innerhalb einer Minute (Host-Konto)'],
    ['Aufstellungen generieren', 'Leere Zellen nach Rang + Verfügbarkeit füllen', 'Nicht-Stammspieler (gelb) = Rang > 4 oder Ersatzspieler. Gelbe Markierung wird aus den aktuellen Rängen erneuert. Saison-Spaltennamen werden mit dem Spieler-Sheet synchronisiert.'],
    ['Neue Halbserie starten', 'Neuer Zeitraum mit aktuellem Spielerkader', 'Fragt Start- und Enddatum ab. Baut das Saison-Sheet leer neu auf. Abwesenheiten vor dem Start werden gelöscht, überlappende auf den Start gesetzt, Abwesenheiten nicht mehr vorhandener Spieler entfernt. Vorher werden Saison-Backup und Abwesenheiten-Backup angelegt.'],
    ['Spieltag-Filter setzen / entfernen', 'Blendet Nicht-Spieltage im Saison-Sheet aus / ein', ''],
    ['Finalisieren + Emails senden', 'Geplant→Final, HTML-Mails an Spieler + Gesamtspielplan', 'Versand innerhalb einer Minute (Host-Konto)'],
    ['Mail-Versand einrichten', 'Einmalig vom Host des Scripts ausführen', 'Richtet den Minutentakt-Versand ein. Danach kommen Änderungs-, Aufstellungs- und Export-Mails einheitlich vom Host-Konto.'],
    ['Autorisierung prüfen', 'Prüft Google-Berechtigungen und legt den onEdit-Trigger an', 'Zeigt auch den Status des Mail-Versands. Die "Sicherheitswarnung" beim ersten Klick nach einem Deployment ist die normale Google-Autorisierung – einmal bestätigen.'],
    ['', '', ''],
    ['BENACHRICHTIGUNGEN', '', ''],
    ['Absender', 'Host-Konto des Scripts', 'Alle Mails werden vom Konto des Script-Hosts versendet (Anzeigename: TeamName Einsatzplaner). Antworten gehen an den Kapitän (Reply-To).'],
    ['Änderungs-Mail', `Nach ${einstellungen.debounceMinuten} Min. an Kapitän (immer) + Checkbox-Inhaber`, 'Nur bei Saison-Änderungen (Aufstellung, Gegner, Startzeit, Status) und Abwesenheiten mit Spieltags-Bezug. Neue, nur geplante Spieltage lösen keine Mail aus.'],
    ['Aufstellungs-Mail', 'HTML mit persönlichem Plan + Gesamtspielplan', 'Ersatzspieler + Nicht-Stammspieler (Rang > 4) gelb hervorgehoben. Spieler ohne E-Mail siehe Änderungs-Mail.'],
    ['Ohne-Email-Hinweis', 'In der Änderungs-Mail (nur für Kapitän)', 'Tabelle mit Spieltag, Spieler, Einsatz (neu/geändert/entfernt) für Spieler ohne hinterlegte E-Mail-Adresse.'],
  ];

  const numCols = 3;
  sheet.getRange(1, 1, rows.length, numCols).setValues(rows);
  sheet.getRange(1, 1, 2, numCols).setFontWeight('bold').setFontSize(14).setBackground('#E8F0FE');
  for (const r of [4, 10, 14, 26, 36]) {
    sheet.getRange(r, 1, 1, numCols).setFontWeight('bold').setFontSize(11).setBackground(HEADER_COLOR).setFontColor(HEADER_FONT_COLOR);
  }
  sheet.setFrozenRows(0);
  return sheet;
}

function buildSpielerSheet(config: SheetConfig): GoogleAppsScript.Spreadsheet.Sheet {
  const sheet = getOrCreateSheet(SHEET_NAMES.SPIELER);
  const headers = ['Name', 'Email', 'Rang', 'Aufstellungsänderungen melden', 'Rolle'];
  const numCols = headers.length;
  sheet.getRange(1, 1, 1, numCols).setValues([headers]); formatHeader(sheet, numCols);

  if (config.spieler.length > 0) {
    sheet.getRange(2, 1, config.spieler.length, numCols).setValues(
      config.spieler.map(s => [s.name, s.email, s.rang, s.aenderungenMelden, s.rolle])
    );
  }

  sheet.setColumnWidth(COL_SPIELER.Name, 200); sheet.setColumnWidth(COL_SPIELER.Email, 280);
  sheet.setColumnWidth(COL_SPIELER.Rang, 60);
  sheet.setColumnWidth(COL_SPIELER.AenderungenMelden, 240); sheet.setColumnWidth(COL_SPIELER.Rolle, 100);

  const lastRow = Math.max(sheet.getMaxRows() - 1, config.spieler.length + 50);
  sheet.getRange(2, COL_SPIELER.Rang, lastRow, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireNumberGreaterThan(0).setAllowInvalid(true).build());
  sheet.getRange(2, COL_SPIELER.AenderungenMelden, lastRow, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireCheckbox().build());
  sheet.getRange(2, COL_SPIELER.Rolle, lastRow, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Kapitän']).setAllowInvalid(true).build());

  sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
  return sheet;
}

function buildAbwesenheitenSheet(config: SheetConfig): GoogleAppsScript.Spreadsheet.Sheet {
  const sheet = getOrCreateSheet(SHEET_NAMES.ABWESENHEITEN);
  const headers = ['Spieler', 'Abwesenheit von', 'Abwesenheit bis', 'Kommentar', 'Validierungsmeldungen'];
  const numCols = headers.length;
  sheet.getRange(1, 1, 1, numCols).setValues([headers]); formatHeader(sheet, numCols);

  if (config.abwesenheiten.length > 0) {
    sheet.getRange(2, 1, config.abwesenheiten.length, numCols).setValues(
      config.abwesenheiten.map(a => [
        a.spieler,
        new Date(a.von),
        new Date(a.bis),
        a.kommentar,
        '',
      ])
    );
  }

  sheet.setColumnWidth(COL_ABWESENHEITEN.Spieler, 200); sheet.setColumnWidth(COL_ABWESENHEITEN.Von, 140);
  sheet.setColumnWidth(COL_ABWESENHEITEN.Bis, 140); sheet.setColumnWidth(COL_ABWESENHEITEN.Kommentar, 350);
  sheet.setColumnWidth(COL_ABWESENHEITEN.Validierung, 300);

  const lastRow = sheet.getMaxRows() - 1;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const spielerSheet = ss.getSheetByName(SHEET_NAMES.SPIELER);
  if (spielerSheet) {
    const spielerLastRow = spielerSheet.getLastRow();
    if (spielerLastRow > 1) {
      sheet.getRange(2, COL_ABWESENHEITEN.Spieler, lastRow, 1).setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInRange(spielerSheet.getRange(2, COL_SPIELER.Name, spielerLastRow - 1, 1))
          .setAllowInvalid(true).build());
    }
  }

  sheet.getRange(2, COL_ABWESENHEITEN.Von, lastRow, 2).setNumberFormat('DD.MM.YYYY');
  // Kalender-Element (Date Picker) für Von und Bis
  const dateValidation = SpreadsheetApp.newDataValidation()
    .requireDate()
    .setAllowInvalid(true)
    .setHelpText('Datum im Kalender auswählen (oder frei eingeben)')
    .build();
  sheet.getRange(2, COL_ABWESENHEITEN.Von, lastRow, 1).setDataValidation(dateValidation);
  sheet.getRange(2, COL_ABWESENHEITEN.Bis, lastRow, 1).setDataValidation(dateValidation);
  sheet.setFrozenRows(1);
  return sheet;
}

const TAGESNAMEN = ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'];

/**
 * Baut das Saison-Sheet neu auf.
 * Ohne Overrides wird die Build-Config verwendet (Erstinstallation / Reset).
 * Für "Neue Halbserie" werden das aktuelle Spieler-Sheet (roster) und der
 * eingegebene Zeitraum übergeben.
 */
function buildSaisonSheet(
  config: SheetConfig,
  roster?: Spieler[],
  beginnOverride?: Date,
  endeOverride?: Date
): GoogleAppsScript.Spreadsheet.Sheet {
  const spieler = roster ?? config.spieler;
  setSaisonPlayerCount(spieler.length);

  const sheet = getOrCreateSheet(SHEET_NAMES.SAISON);
  const numCols = saisonColCount();

  const headers: string[] = ['Datum', 'Wochentag', 'Gegner', 'Startzeit', 'Heim / Auswärts'];
  for (const s of spieler) headers.push(s.name);
  headers.push('Ersatzspieler 1', 'Ersatzspieler 2', 'Ersatzspieler 3', 'Status', 'Kommentar', 'Validierungsmeldungen');

  sheet.getRange(1, 1, 1, numCols).setValues([headers]); formatHeader(sheet, numCols);

  sheet.setColumnWidth(saisonDatumCol(), 100); sheet.setColumnWidth(saisonWochentagCol(), 80);
  sheet.setColumnWidth(saisonGegnerCol(), 200); sheet.setColumnWidth(saisonStartzeitCol(), 80);
  sheet.setColumnWidth(saisonHeimAuswaertsCol(), 100);
  for (let i = 0; i < spieler.length; i++) sheet.setColumnWidth(saisonSpielerCol(i), 130);
  sheet.setColumnWidth(saisonErsatzCol(0), 150); sheet.setColumnWidth(saisonErsatzCol(1), 150);
  sheet.setColumnWidth(saisonErsatzCol(2), 150);
  sheet.setColumnWidth(saisonStatusCol(), 100); sheet.setColumnWidth(saisonKommentarCol(), 250);
  sheet.setColumnWidth(saisonValidierungCol(), 250);

  const beginn = new Date(beginnOverride ?? config.einstellungen.saisonBeginn); beginn.setHours(0, 0, 0, 0);
  const ende = new Date(endeOverride ?? config.einstellungen.saisonEnde); ende.setHours(0, 0, 0, 0);
  const dayCount = Math.floor((ende.getTime() - beginn.getTime()) / 86400000) + 1;

  for (let row = 0; row < dayCount; row++) {
    const d = new Date(beginn.getTime() + row * 86400000);
    sheet.getRange(row + 2, saisonDatumCol()).setValue(d).setNumberFormat('DD.MM.YYYY');
    sheet.getRange(row + 2, saisonWochentagCol()).setValue(TAGESNAMEN[d.getDay()]);
  }

  const lastRow = dayCount + 1;
  sheet.getRange(2, saisonDatumCol(), lastRow - 1, 1).setNumberFormat('DD.MM.YYYY');
  sheet.getRange(2, saisonStartzeitCol(), lastRow - 1, 1).setNumberFormat('HH:MM');

  sheet.getRange(2, saisonHeimAuswaertsCol(), lastRow - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Heim', 'Auswärts']).setAllowInvalid(true).build());

  for (let i = 0; i < spieler.length; i++) {
    sheet.getRange(2, saisonSpielerCol(i), lastRow - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(ALLE_AUFSTELLUNGS_TYPEN).setAllowInvalid(true).build());
  }

  sheet.getRange(2, saisonStatusCol(), lastRow - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Geplant', 'Final']).setAllowInvalid(true).build());

  sheet.setConditionalFormatRules(buildSaisonConditionalFormats(sheet, lastRow, spieler));

  applySpieltagFilter(sheet, config);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(saisonHeimAuswaertsCol());
  return sheet;
}

/**
 * Erzeugt die bedingten Formatierungen des Saison-Sheets:
 * Status-Farben, gelb für Ersatzspieler und Rang > 4, rot für ✗-Abwesenheiten.
 * Die ✗-Regel steht zuletzt (höchste visuelle Priorität).
 */
function buildSaisonConditionalFormats(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  lastRow: number,
  spieler: Array<{ name: string; rang: number }>
): GoogleAppsScript.Spreadsheet.ConditionalFormatRule[] {
  const cfRules: GoogleAppsScript.Spreadsheet.ConditionalFormatRule[] = [];
  const firstPlayerCol = saisonSpielerCol(0);

  const statusRange = sheet.getRange(2, saisonStatusCol(), lastRow - 1, 1);
  cfRules.push(
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Final').setBackground(STATUS_FINAL_COLOR).setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Geplant').setBackground(STATUS_GEPLANT_COLOR).setRanges([statusRange]).build(),
  );

  // Ersatzspieler-Spalten: gelb nur wenn Zelle gefüllt ist
  cfRules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=${colLetter(saisonErsatzCol(0))}2<>""`)
      .setBackground(ERSATZ_COLOR)
      .setRanges([sheet.getRange(2, saisonErsatzCol(0), lastRow - 1, 3)])
      .build(),
  );

  // Rang > 4 Spieler-Spalten: gelb wenn Aufstellung eingetragen
  for (let i = 0; i < spieler.length; i++) {
    if (spieler[i].rang > 4) {
      const col = saisonSpielerCol(i);
      cfRules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied(`=${colLetter(col)}2<>""`)
          .setBackground(ERSATZ_COLOR)
          .setRanges([sheet.getRange(2, col, lastRow - 1, 1)])
          .build(),
      );
    }
  }

  // ✗-Zellen in allen Spieler-Spalten rot hinterlegen
  cfRules.push(
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✗').setBackground(ABWESEN_COLOR)
      .setRanges([sheet.getRange(2, firstPlayerCol, lastRow - 1,
        saisonSpielerCol(spieler.length - 1) - firstPlayerCol + 1)]).build(),
  );

  return cfRules;
}

/**
 * Setzt den Spieltag-Filter auf dem Saison-Sheet: Alle Wochentage ohne
 * Spieltag (laut einstellungen.spieltage) werden ausgeblendet.
 * Ein vorhandener Filter wird vorher entfernt.
 */
function applySpieltagFilter(sheet: GoogleAppsScript.Spreadsheet.Sheet, config: SheetConfig): void {
  setSaisonLayoutFromSheet(sheet);
  const lastRow = Math.max(sheet.getLastRow(), 2);
  const existing = sheet.getFilter();
  if (existing) existing.remove();

  const filterRange = sheet.getRange(1, 1, lastRow, saisonColCount());
  const filter = filterRange.createFilter();
  const spieltagNames = config.einstellungen.spieltage.map(d => TAGESNAMEN[d]);
  filter.setColumnFilterCriteria(saisonWochentagCol(),
    SpreadsheetApp.newFilterCriteria()
      .setHiddenValues(TAGESNAMEN.filter(t => !spieltagNames.includes(t)))
      .build()
  );
}

/** Entfernt einen eventuell vorhandenen Filter vom Saison-Sheet. */
function removeSpieltagFilter(sheet: GoogleAppsScript.Spreadsheet.Sheet): void {
  const existing = sheet.getFilter();
  if (existing) existing.remove();
}

function buildAenderungslogSheet(): GoogleAppsScript.Spreadsheet.Sheet {
  const sheet = getOrCreateSheet(SHEET_NAMES.AENDERUNGSLOG);
  const headers = ['Zeitstempel', 'Bereich', 'Alter Wert', 'Neuer Wert', 'Bearbeiter'];
  const numCols = headers.length;
  sheet.getRange(1, 1, 1, numCols).setValues([headers]); formatHeader(sheet, numCols);
  sheet.setColumnWidth(COL_AENDERUNGSLOG.Zeitstempel, 160); sheet.setColumnWidth(COL_AENDERUNGSLOG.Bereich, 150);
  sheet.setColumnWidth(COL_AENDERUNGSLOG.AlterWert, 250); sheet.setColumnWidth(COL_AENDERUNGSLOG.NeuerWert, 250);
  sheet.setColumnWidth(COL_AENDERUNGSLOG.Bearbeiter, 200);
  sheet.getRange(1, COL_AENDERUNGSLOG.Zeitstempel, sheet.getMaxRows(), 1).setNumberFormat('DD.MM.YYYY HH:MM:SS');
  sheet.setFrozenRows(1); sheet.hideSheet();
  return sheet;
}

function colLetter(col: number): string {
  let s = '';
  while (col > 0) {
    col--;
    s = String.fromCharCode(65 + (col % 26)) + s;
    col = Math.floor(col / 26);
  }
  return s;
}

function buildAllSheets(config: SheetConfig): void {
  buildDokumentationSheet(config.einstellungen);
  buildSpielerSheet(config);
  buildAbwesenheitenSheet(config);
  buildSaisonSheet(config);
  buildAenderungslogSheet();
  generateAufstellungen();

  const knownNames: ReadonlySet<string> = new Set(Object.values(SHEET_NAMES));
  const backupNames = new Set(['Saison-Backup', 'Abwesenheiten-Backup']);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (const s of ss.getSheets()) {
    if (!knownNames.has(s.getName()) && !backupNames.has(s.getName())) ss.deleteSheet(s);
  }
  ss.setActiveSheet(ss.getSheetByName(SHEET_NAMES.SAISON)!);
}
