declare const LOGO_BASE64: string;

enum COL_SPIELER {
  Name = 1,
  Email = 2,
  Rang = 3,
  AenderungenMelden = 4,
  Rolle = 5,
}

enum COL_ABWESENHEITEN {
  Spieler = 1,
  Von = 2,
  Bis = 3,
  Kommentar = 4,
  Validierung = 5,
}

enum COL_AENDERUNGSLOG {
  Zeitstempel = 1,
  Bereich = 2,
  AlterWert = 3,
  NeuerWert = 4,
  Bearbeiter = 5,
}

function saisonDatumCol(): number { return 1; }
function saisonWochentagCol(): number { return 2; }
function saisonGegnerCol(): number { return 3; }
function saisonStartzeitCol(): number { return 4; }
function saisonHeimAuswaertsCol(): number { return 5; }
function saisonSpielerColStart(): number { return 6; }

/**
 * Anzahl der Spieler-Spalten im aktuell betrachteten Saison-Sheet.
 * Wird pro Ausführung aus der Kopfzeile des Saison-Sheets ermittelt und
 * überschreibt den Build-Zeitpunkt-Wert aus SHEET_CONFIG.
 */
let SAISON_LAYOUT_PLAYER_COUNT: number | null = null;

function saisonPlayerCount(): number {
  return SAISON_LAYOUT_PLAYER_COUNT ?? SHEET_CONFIG.spieler.length;
}

function setSaisonPlayerCount(count: number): void {
  SAISON_LAYOUT_PLAYER_COUNT = count;
}

/** Ermittelt die Spieleranzahl aus der Saison-Kopfzeile (Anker "Ersatzspieler 1"). */
function inferSaisonPlayerCountFromHeaders(headers: string[], lastColumn: number): number {
  const anchor = headers.findIndex(h => String(h || '').trim() === 'Ersatzspieler 1');
  if (anchor >= saisonSpielerColStart() - 1) {
    return anchor - (saisonSpielerColStart() - 1);
  }
  const inferred = lastColumn - (saisonSpielerColStart() - 1) - 6;
  return inferred > 0 ? inferred : SHEET_CONFIG.spieler.length;
}

function getSaisonPlayerCount(sheet: GoogleAppsScript.Spreadsheet.Sheet): number {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < saisonSpielerColStart()) return 0;
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0] as string[];
  return inferSaisonPlayerCountFromHeaders(headers, lastColumn);
}

/** Setzt das Layout auf das übergebene Sheet (bzw. auf die Build-Config ohne Sheet). */
function setSaisonLayoutFromSheet(sheet: GoogleAppsScript.Spreadsheet.Sheet | null): number {
  const count = sheet ? getSaisonPlayerCount(sheet) : SHEET_CONFIG.spieler.length;
  SAISON_LAYOUT_PLAYER_COUNT = count;
  return count;
}

function saisonSpielerCol(playerIndex: number): number {
  return saisonSpielerColStart() + playerIndex;
}

function saisonErsatzColStart(): number {
  return saisonSpielerColStart() + saisonPlayerCount();
}

function saisonErsatzCol(index: number): number {
  return saisonErsatzColStart() + index;
}

function saisonStatusCol(): number {
  return saisonErsatzColStart() + 3;
}

function saisonKommentarCol(): number {
  return saisonStatusCol() + 1;
}

function saisonValidierungCol(): number {
  return saisonStatusCol() + 2;
}

function saisonColCount(): number {
  return saisonValidierungCol();
}

interface Spieler {
  name: string;
  email: string;
  rang: number;
  aenderungenMelden: boolean;
  rolle: 'Kapitän' | '';
}

interface Abwesenheit {
  spieler: string;
  von: Date;
  bis: Date;
  kommentar: string;
}

type AufstellungsTyp = 'Einzel+Doppel' | 'Einzel' | 'Doppel';

const ALLE_AUFSTELLUNGS_TYPEN: AufstellungsTyp[] = ['Einzel+Doppel', 'Einzel', 'Doppel'];

interface Einstellungen {
  sheetTitel: string;
  teamName: string;
  saison: string;
  saisonBeginn: Date;
  saisonEnde: Date;
  debounceMinuten: number;
  spieltage: number[];
  spielformat: {
    einzel: number;
    doppel: number;
    system: string;
  };
}

interface SheetConfig {
  spieler: Spieler[];
  abwesenheiten: Abwesenheit[];
  einstellungen: Einstellungen;
}

type AufstellungsZelle = AufstellungsTyp | '';

interface SaisonValidierung {
  einzelCount: number;
  doppelCount: number;
  ersatzCount: number;
  gesamtCount: number;
  warnungen: string[];
}
