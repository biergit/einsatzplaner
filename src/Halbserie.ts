/// <reference path="ConfigTypes.ts" />

interface AbwesenheitRawRow {
  spieler: string;
  von: Date | null;
  bis: Date | null;
  kommentar: string;
}

interface AbwesenheitCleanRow {
  spieler: string;
  von: Date;
  bis: Date;
  kommentar: string;
}

interface HalbseriePlan {
  start: Date;
  kept: AbwesenheitCleanRow[];
  deletedUnknown: number;
  deletedBeforeStart: number;
  deletedInvalid: number;
  adjusted: number;
}

/** Liest alle belegten Abwesenheitszeilen (inkl. ungültiger Datumswerte). */
function readAbwesenheitRows(sheet: GoogleAppsScript.Spreadsheet.Sheet): AbwesenheitRawRow[] {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, COL_ABWESENHEITEN.Kommentar).getValues();
  const rows: AbwesenheitRawRow[] = [];
  for (const r of data) {
    const spieler = String(r[COL_ABWESENHEITEN.Spieler - 1] || '').trim();
    const von = toDate(r[COL_ABWESENHEITEN.Von - 1]);
    const bis = toDate(r[COL_ABWESENHEITEN.Bis - 1]);
    const kommentar = String(r[COL_ABWESENHEITEN.Kommentar - 1] || '').trim();
    if (!spieler && !von && !bis && !kommentar) continue;
    rows.push({ spieler, von, bis, kommentar });
  }
  return rows;
}

/**
 * Wendet die Regeln für eine neue Halbserie auf die Abwesenheiten an:
 * - Spieler nicht mehr im Kader → löschen
 * - vollständig vor dem Start → löschen
 * - überlappend mit dem Start → Von auf Start setzen
 * - unvollständige/ungültige Zeilen → löschen
 *
 * Rein funktional, damit die Regeln testbar sind.
 */
function planHalbserie(
  rows: AbwesenheitRawRow[],
  rosterNames: string[],
  start: Date
): HalbseriePlan {
  const roster = new Set(rosterNames);
  const startDay = new Date(start);
  startDay.setHours(0, 0, 0, 0);

  const kept: AbwesenheitCleanRow[] = [];
  let deletedUnknown = 0;
  let deletedBeforeStart = 0;
  let deletedInvalid = 0;
  let adjusted = 0;

  for (const row of rows) {
    if (!row.spieler || !roster.has(row.spieler)) {
      deletedUnknown++;
      continue;
    }
    if (!row.von || !row.bis) {
      deletedInvalid++;
      continue;
    }

    const von = new Date(row.von);
    const bis = new Date(row.bis);
    von.setHours(0, 0, 0, 0);
    bis.setHours(0, 0, 0, 0);

    if (bis.getTime() < startDay.getTime()) {
      deletedBeforeStart++;
      continue;
    }

    if (von.getTime() < startDay.getTime()) {
      von.setTime(startDay.getTime());
      adjusted++;
    }

    if (bis.getTime() < von.getTime()) {
      deletedInvalid++;
      continue;
    }

    kept.push({ spieler: row.spieler, von, bis, kommentar: row.kommentar });
  }

  return { start: startDay, kept, deletedUnknown, deletedBeforeStart, deletedInvalid, adjusted };
}

/** Schreibt die bereinigten Abwesenheiten zurück und stellt die Validierungen wieder her. */
function writeAbwesenheiten(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  kept: AbwesenheitCleanRow[]
): void {
  const lastRow = Math.max(sheet.getLastRow(), 2);
  sheet.getRange(2, 1, lastRow - 1, COL_ABWESENHEITEN.Validierung).clearContent();

  if (kept.length > 0) {
    sheet.getRange(2, 1, kept.length, COL_ABWESENHEITEN.Kommentar).setValues(
      kept.map(a => [a.spieler, a.von, a.bis, a.kommentar])
    );
    sheet.getRange(2, COL_ABWESENHEITEN.Von, kept.length, 2).setNumberFormat('DD.MM.YYYY');
  }

  restoreAbwesenheitenValidations(sheet);
}

/** Kopiert ein Sheet in ein verstecktes Backup-Sheet (vorheriges Backup wird ersetzt). */
function backupSheet(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  sourceName: string,
  backupName: string
): void {
  const source = ss.getSheetByName(sourceName);
  if (!source) return;

  const old = ss.getSheetByName(backupName);
  if (old) ss.deleteSheet(old);

  const copy = source.copyTo(ss);
  copy.setName(backupName);
  copy.hideSheet();
}

/**
 * Baut die Saison für eine neue Halbserie komplett leer neu auf.
 * Der Kader kommt ausschließlich aus dem aktuellen Spieler-Sheet.
 */
function startNeueHalbserie(
  start: Date,
  ende: Date,
  roster: Spieler[],
  plan: HalbseriePlan
): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const wasRunning = props.getProperty('SHEET_BUILDER_RUNNING') === 'true';

  props.setProperty('SHEET_BUILDER_RUNNING', 'true');
  try {
    // Offene Änderungen aus der manuellen Bearbeitung verwerfen — die neue
    // Halbserie ist ein bewusster Schnitt und soll keine alten Mails auslösen.
    for (const key of ['PENDING_EDITS', 'ABW_SNAPSHOT', 'SPIELER_SNAPSHOT', 'SAISON_SNAPSHOT', 'ABW_AFFECTED', 'SUPPRESS_NOTIFICATION']) {
      props.deleteProperty(key);
    }

    backupSheet(ss, SHEET_NAMES.SAISON, 'Saison-Backup');
    backupSheet(ss, SHEET_NAMES.ABWESENHEITEN, 'Abwesenheiten-Backup');

    const abwesenheitenSheet = ss.getSheetByName(SHEET_NAMES.ABWESENHEITEN);
    if (!abwesenheitenSheet) throw new Error('Abwesenheiten-Sheet nicht gefunden.');
    writeAbwesenheiten(abwesenheitenSheet, plan.kept);

    buildSaisonSheet(SHEET_CONFIG, roster, start, ende);

    props.setProperty('HALBSERIE_START', Utilities.formatDate(start, 'Europe/Berlin', 'yyyy-MM-dd'));
    props.setProperty('HALBSERIE_ENDE', Utilities.formatDate(ende, 'Europe/Berlin', 'yyyy-MM-dd'));

    generateAufstellungen();
    saveSheetSnapshots(ss);

    const saisonSheet = ss.getSheetByName(SHEET_NAMES.SAISON);
    if (saisonSheet) ss.setActiveSheet(saisonSheet);

    logHalbserie(start, ende, roster.length, plan);
  } finally {
    if (wasRunning) props.setProperty('SHEET_BUILDER_RUNNING', 'true');
    else props.deleteProperty('SHEET_BUILDER_RUNNING');
  }
}

function logHalbserie(start: Date, ende: Date, playerCount: number, plan: HalbseriePlan): void {
  const user = Session.getActiveUser().getEmail() || 'Unbekannt';
  logChange({
    timestamp: Date.now(),
    sheetName: 'Halbserie',
    rangeA1: 'A1',
    alterWert: '(vorherige Halbserie)',
    neuerWert:
      `${Utilities.formatDate(start, 'Europe/Berlin', 'dd.MM.yyyy')} – ` +
      `${Utilities.formatDate(ende, 'Europe/Berlin', 'dd.MM.yyyy')} | ` +
      `${playerCount} Spieler | Abwesenheiten: ${plan.deletedUnknown} entfernt (Spieler), ` +
      `${plan.deletedBeforeStart} vor Start, ${plan.adjusted} angepasst, ${plan.deletedInvalid} ungültig`,
    bearbeiter: user,
  });
}
