import { describe, it, expect } from 'vitest';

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

function planHalbserie(rows: AbwesenheitRawRow[], rosterNames: string[], start: Date): HalbseriePlan {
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

function d(iso: string): Date {
  const [y, m, day] = iso.split('-').map(Number);
  return new Date(y, m - 1, day);
}

describe('Neue Halbserie: Abwesenheitsregeln', () => {
  const start = d('2027-01-10');
  const roster = ['Anna', 'Bernd'];

  it('löscht Abwesenheiten von Spielern, die nicht mehr im Kader sind', () => {
    const plan = planHalbserie(
      [{ spieler: 'Clara', von: d('2027-02-01'), bis: d('2027-02-02'), kommentar: '' }],
      roster,
      start
    );
    expect(plan.deletedUnknown).toBe(1);
    expect(plan.kept).toHaveLength(0);
  });

  it('löscht Abwesenheiten, die vollständig vor dem Start liegen', () => {
    const plan = planHalbserie(
      [{ spieler: 'Anna', von: d('2027-01-01'), bis: d('2027-01-09'), kommentar: 'Urlaub' }],
      roster,
      start
    );
    expect(plan.deletedBeforeStart).toBe(1);
    expect(plan.kept).toHaveLength(0);
  });

  it('behält eine Abwesenheit, die genau am Start endet', () => {
    const plan = planHalbserie(
      [{ spieler: 'Anna', von: d('2027-01-01'), bis: d('2027-01-10'), kommentar: 'Urlaub' }],
      roster,
      start
    );
    expect(plan.deletedBeforeStart).toBe(0);
    expect(plan.adjusted).toBe(1);
    expect(plan.kept).toHaveLength(1);
    expect(plan.kept[0].von.getTime()).toBe(start.getTime());
  });

  it('setzt bei einer überlappenden Abwesenheit den Beginn auf den Start', () => {
    const plan = planHalbserie(
      [{ spieler: 'Bernd', von: d('2027-01-05'), bis: d('2027-01-20'), kommentar: 'Verletzung' }],
      roster,
      start
    );
    expect(plan.adjusted).toBe(1);
    expect(plan.kept[0].von.getTime()).toBe(start.getTime());
    expect(plan.kept[0].bis.getTime()).toBe(d('2027-01-20').getTime());
    expect(plan.kept[0].kommentar).toBe('Verletzung');
  });

  it('behält Abwesenheiten, die nach dem Start beginnen', () => {
    const plan = planHalbserie(
      [{ spieler: 'Anna', von: d('2027-03-01'), bis: d('2027-03-05'), kommentar: '' }],
      roster,
      start
    );
    expect(plan.adjusted).toBe(0);
    expect(plan.kept).toHaveLength(1);
  });

  it('löscht unvollständige Zeilen', () => {
    const plan = planHalbserie(
      [
        { spieler: 'Anna', von: null, bis: d('2027-02-01'), kommentar: '' },
        { spieler: 'Bernd', von: d('2027-02-01'), bis: null, kommentar: '' },
      ],
      roster,
      start
    );
    expect(plan.deletedInvalid).toBe(2);
    expect(plan.kept).toHaveLength(0);
  });
});

describe('Saison-Layout aus der Kopfzeile', () => {
  const SPIELER_COL_START = 6;

  function infer(headers: string[], lastColumn: number, fallback: number): number {
    const anchor = headers.findIndex(h => String(h || '').trim() === 'Ersatzspieler 1');
    if (anchor >= SPIELER_COL_START - 1) return anchor - (SPIELER_COL_START - 1);
    const inferred = lastColumn - (SPIELER_COL_START - 1) - 6;
    return inferred > 0 ? inferred : fallback;
  }

  it('erkennt 8 Spieler-Spalten, auch wenn die Namen fehlen', () => {
    const headers = ['Datum', 'Wochentag', '', '', '', '', '', '', '', '', '', '', '', 'Ersatzspieler 1', 'Ersatzspieler 2', 'Ersatzspieler 3', 'Status', 'Kommentar'];
    expect(infer(headers, 18, 7)).toBe(8);
  });

  it('erkennt 7 Spieler-Spalten aus der vollständigen Kopfzeile', () => {
    const headers = ['Datum', 'Wochentag', 'Gegner', 'Startzeit', 'Heim / Auswärts', 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'Ersatzspieler 1', 'Ersatzspieler 2', 'Ersatzspieler 3', 'Status', 'Kommentar', 'Validierungsmeldungen'];
    expect(infer(headers, 18, 7)).toBe(7);
  });

  it('fällt ohne erkennbaren Anker auf die Konfiguration zurück', () => {
    expect(infer(['Datum'], 1, 7)).toBe(7);
  });
});
