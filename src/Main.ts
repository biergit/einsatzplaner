/// <reference path="ConfigTypes.ts" />

function onOpen(): void {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureCanonicalSheetNames(ss);

  ui.createMenu('Einsatzplaner')
    .addItem('Aufstellungen generieren', 'menuAufstellungenGenerieren')
    .addItem('Neue Halbserie starten', 'menuNeueHalbserie')
    .addSeparator()
    .addItem('Finalisieren + Emails senden', 'menuFinalisierenUndSenden')
    .addSeparator()
    .addItem('Spieltag-Filter setzen', 'menuSpieltagFilterSetzen')
    .addItem('Spieltag-Filter entfernen', 'menuSpieltagFilterEntfernen')
    .addSeparator()
    .addItem('Daten exportieren', 'menuDatenExportieren')
    .addSeparator()
    .addItem('Mail-Versand einrichten', 'menuMailVersandEinrichten')
    .addItem('Autorisierung prüfen', 'menuAutorisierungPruefen')
    .addSeparator()
    .addSubMenu(ui.createMenu('Danger Zone')
      .addItem('Sheet aus Konfiguration neu aufbauen', 'menuSheetNeuAufbauen'))
    .addToUi();

  // Nach einem Deployment die Dokumentation einmalig automatisch aktualisieren,
  // ohne Saison-, Spieler- oder Abwesenheitsdaten anzutasten.
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('DOKUMENTATION_VERSION') !== DOKUMENTATION_VERSION) {
      const activeName = ss.getActiveSheet().getName();
      buildDokumentationSheet(SHEET_CONFIG.einstellungen);
      const target = ss.getSheetByName(activeName);
      if (target) ss.setActiveSheet(target);
      props.setProperty('DOKUMENTATION_VERSION', DOKUMENTATION_VERSION);
    }
  } catch (e) {
    Logger.log(`onOpen: Dokumentation konnte nicht aktualisiert werden — ${e}`);
  }

  saveSheetSnapshots(ss);
}

function menuSpieltagFilterSetzen(): void {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureCanonicalSheetNames(ss);
  const saisonSheet = ss.getSheetByName(SHEET_NAMES.SAISON);
  if (!saisonSheet) {
    ui.alert('Fehler', 'Saison-Sheet nicht gefunden.', ui.ButtonSet.OK);
    return;
  }
  applySpieltagFilter(saisonSheet, SHEET_CONFIG);
  ui.alert('Fertig', 'Der Spieltag-Filter wurde gesetzt. Es werden nur noch Spieltage angezeigt.', ui.ButtonSet.OK);
}

function menuSpieltagFilterEntfernen(): void {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureCanonicalSheetNames(ss);
  const saisonSheet = ss.getSheetByName(SHEET_NAMES.SAISON);
  if (!saisonSheet) {
    ui.alert('Fehler', 'Saison-Sheet nicht gefunden.', ui.ButtonSet.OK);
    return;
  }
  removeSpieltagFilter(saisonSheet);
  ui.alert('Fertig', 'Der Spieltag-Filter wurde entfernt. Alle Tage sind wieder sichtbar.', ui.ButtonSet.OK);
}

function menuMailVersandEinrichten(): void {
  const ui = SpreadsheetApp.getUi();
  try {
    const email = setupMailPoller();
    ui.alert(
      'Mail-Versand eingerichtet',
      `Ab jetzt werden alle automatischen Mails von diesem Konto versendet:\n${email || 'Unbekannt'}\n\nDer Versand erfolgt im Minutentakt (Google-Apps-Script-Trigger).`,
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('Fehler', `Einrichtung des Mail-Versands fehlgeschlagen:\n${e}`, ui.ButtonSet.OK);
  }
}

function menuAutorisierungPruefen(): void {
  const ui = SpreadsheetApp.getUi();
  try {
    const email = Session.getActiveUser().getEmail();
    autorisiere();
    const owner = getMailPollerOwner();
    const mailStatus = isMailPollerActive()
      ? `aktiv${owner ? ` (Absender: ${owner})` : ''}`
      : 'NICHT eingerichtet — bitte "Mail-Versand einrichten" ausführen';
    ui.alert(
      'Autorisierung OK',
      `Angemeldet als: ${email || 'Unbekannt'}\nMail-Versand: ${mailStatus}\n\nHinweis: Die "Sicherheitswarnung" beim ersten Klick nach einem Deployment ist die normale Google-Autorisierung – einmal bestätigen, danach läuft alles ohne weitere Nachfrage.`,
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('Fehler', `Autorisierung fehlgeschlagen:\n${e}`, ui.ButtonSet.OK);
  }
}

function menuSheetNeuAufbauen(): void {
  const ui = SpreadsheetApp.getUi();
  const antwort = ui.alert(
    'Sheet aus Konfiguration neu aufbauen',
    'Achtung: Alle bestehenden Daten werden gelöscht und aus der beim letzten Deploy gespeicherten Konfiguration neu aufgebaut.\n\n' +
    'Manuell geänderte Spieler, Ränge, Abwesenheiten und der Saison-Zeitraum gehen dabei verloren.\n\n' +
    'Für eine neue Halbserie bitte "Neue Halbserie starten" verwenden.\n\nBist du sicher?',
    ui.ButtonSet.YES_NO
  );

  if (antwort !== ui.Button.YES) return;

  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('SHEET_BUILDER_RUNNING', 'true');
    props.deleteProperty('SUPPRESS_NOTIFICATION');
    props.deleteProperty('HALBSERIE_START');
    props.deleteProperty('HALBSERIE_ENDE');
    buildAllSheets(SHEET_CONFIG);
    SpreadsheetApp.getActiveSpreadsheet().rename(SHEET_CONFIG.einstellungen.sheetTitel);
    saveSheetSnapshots(SpreadsheetApp.getActiveSpreadsheet());
    cleanupTriggers();
    ensureOnEditTrigger();
    props.setProperty('SHEET_BUILDER_RUNNING', 'false');
    ui.alert('Fertig', 'Das Sheet wurde erfolgreich neu aufgebaut.', ui.ButtonSet.OK);
  } catch (e) {
    PropertiesService.getScriptProperties().setProperty('SHEET_BUILDER_RUNNING', 'false');
    ui.alert('Fehler', `Beim Aufbau des Sheets ist ein Fehler aufgetreten:\n${e}`, ui.ButtonSet.OK);
  }
}

function menuDatenExportieren(): void {
  const ui = SpreadsheetApp.getUi();
  if (!isMailPollerActive()) {
    ui.alert('Mail-Versand nicht eingerichtet',
      'Der automatische Mail-Versand ist noch nicht eingerichtet.\n\nBitte den Host des Scripts einmalig "Mail-Versand einrichten" ausführen lassen.',
      ui.ButtonSet.OK);
    return;
  }
  const email = Session.getActiveUser().getEmail();
  if (!email || !email.includes('@')) {
    ui.alert('Fehler', 'Export per E-Mail benötigt ein Google-Konto. Deine E-Mail-Adresse konnte nicht ermittelt werden.', ui.ButtonSet.OK);
    return;
  }
  try {
    enqueueMailJob('export');
    ui.alert(
      'Export beauftragt',
      'Die Rohdaten werden innerhalb einer Minute per E-Mail verschickt. Die Tabellen können per Copy & Paste direkt in Google Sheets oder eine .tsv-Datei eingefügt werden.',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('Fehler', `Beim Export ist ein Fehler aufgetreten:\n${e}`, ui.ButtonSet.OK);
  }
}

function menuAufstellungenGenerieren(): void {
  try {
    const warnings = generateAufstellungen();
    const zusatz = warnings.length > 0 ? `\n\nHinweise:\n- ${warnings.join('\n- ')}` : '';
    SpreadsheetApp.getUi().alert('Fertig', `Die Aufstellungen wurden generiert.${zusatz}`, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    SpreadsheetApp.getUi().alert('Fehler', `Beim Generieren ist ein Fehler aufgetreten:\n${e}`, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function menuNeueHalbserie(): void {
  const ui = SpreadsheetApp.getUi();

  const startAntwort = ui.prompt('Neue Halbserie', 'Startdatum (TT.MM.JJJJ):', ui.ButtonSet.OK_CANCEL);
  if (startAntwort.getSelectedButton() !== ui.Button.OK) return;
  const start = parseHalbserieDatum(startAntwort.getResponseText());
  if (!start) {
    ui.alert('Fehler', 'Das Startdatum konnte nicht gelesen werden. Bitte im Format TT.MM.JJJJ eingeben.', ui.ButtonSet.OK);
    return;
  }

  const endAntwort = ui.prompt('Neue Halbserie', 'Enddatum (TT.MM.JJJJ):', ui.ButtonSet.OK_CANCEL);
  if (endAntwort.getSelectedButton() !== ui.Button.OK) return;
  const ende = parseHalbserieDatum(endAntwort.getResponseText());
  if (!ende) {
    ui.alert('Fehler', 'Das Enddatum konnte nicht gelesen werden. Bitte im Format TT.MM.JJJJ eingeben.', ui.ButtonSet.OK);
    return;
  }

  if (ende.getTime() < start.getTime()) {
    ui.alert('Fehler', 'Das Enddatum darf nicht vor dem Startdatum liegen.', ui.ButtonSet.OK);
    return;
  }

  const dayCount = Math.floor((ende.getTime() - start.getTime()) / 86400000) + 1;
  if (dayCount > 370) {
    ui.alert('Fehler', `Der Zeitraum umfasst ${dayCount} Tage. Bitte einen Zeitraum von höchstens 370 Tagen wählen.`, ui.ButtonSet.OK);
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureCanonicalSheetNames(ss);
  const spielerSheet = ss.getSheetByName(SHEET_NAMES.SPIELER);
  const abwesenheitenSheet = ss.getSheetByName(SHEET_NAMES.ABWESENHEITEN);
  if (!spielerSheet || !abwesenheitenSheet) {
    const vorhanden = ss.getSheets().map(s => `"${s.getName()}"`).join(', ');
    ui.alert(
      'Fehler',
      `Spieler- oder Abwesenheiten-Sheet nicht gefunden.\n\n` +
      `Vorhandene Sheets: ${vorhanden}\n\n` +
      `Erwartet: "${SHEET_NAMES.SPIELER}" und "${SHEET_NAMES.ABWESENHEITEN}".`,
      ui.ButtonSet.OK
    );
    return;
  }

  const roster = readSpieler(spielerSheet);
  if (roster.length === 0) {
    ui.alert('Fehler', 'Im Spieler-Sheet ist kein Spieler mit Namen eingetragen.', ui.ButtonSet.OK);
    return;
  }

  const plan = planHalbserie(readAbwesenheitRows(abwesenheitenSheet), roster.map(s => s.name), start);

  const abwLines: string[] = [];
  if (plan.deletedUnknown > 0) abwLines.push(`- ${plan.deletedUnknown} gelöscht (Spieler nicht mehr im Spieler-Sheet)`);
  if (plan.deletedBeforeStart > 0) abwLines.push(`- ${plan.deletedBeforeStart} gelöscht (vollständig vor dem Start)`);
  if (plan.adjusted > 0) abwLines.push(`- ${plan.adjusted} angepasst (Beginn auf Startdatum gesetzt)`);
  if (plan.deletedInvalid > 0) abwLines.push(`- ${plan.deletedInvalid} gelöscht (ungültig/ohne vollständiges Datum)`);
  abwLines.push(`- ${plan.kept.length} übernommen (ab Startdatum)`);

  const msg =
    `Zeitraum: ${formatHalbserieDatum(start)} – ${formatHalbserieDatum(ende)} (${dayCount} Tage)\n` +
    `Spieler aus dem Spieler-Sheet: ${roster.length}\n\n` +
    `Abwesenheiten:\n${abwLines.join('\n')}\n\n` +
    `Die bisherige Saison und die Abwesenheiten werden als Backup gesichert.\n` +
    `Das neue Saison-Sheet startet komplett leer.\n\nFortfahren?`;

  const antwort = ui.alert('Neue Halbserie starten?', msg, ui.ButtonSet.YES_NO);
  if (antwort !== ui.Button.YES) return;

  try {
    startNeueHalbserie(start, ende, roster, plan);
    ui.alert(
      'Fertig',
      `Die neue Halbserie ${formatHalbserieDatum(start)} – ${formatHalbserieDatum(ende)} wurde angelegt.\n\n` +
      `Spieler: ${roster.length}\n` +
      `Backups: Saison-Backup, Abwesenheiten-Backup`,
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('Fehler', `Beim Anlegen der neuen Halbserie ist ein Fehler aufgetreten:\n${e}`, ui.ButtonSet.OK);
  }
}

function parseHalbserieDatum(text: string): Date | null {
  const d = toDate(String(text || '').trim());
  if (!d) return null;
  d.setHours(0, 0, 0, 0);
  return d;
}

function formatHalbserieDatum(d: Date): string {
  return Utilities.formatDate(d, 'Europe/Berlin', 'dd.MM.yyyy');
}

function menuFinalisierenUndSenden(): void {
  const ui = SpreadsheetApp.getUi();
  if (!isMailPollerActive()) {
    ui.alert('Mail-Versand nicht eingerichtet',
      'Der automatische Mail-Versand ist noch nicht eingerichtet.\n\nBitte den Host des Scripts einmalig "Mail-Versand einrichten" ausführen lassen.',
      ui.ButtonSet.OK);
    return;
  }

  const antwort = ui.alert(
    'Finalisieren + Emails senden',
    'Alle Aufstellungen mit Status "Geplant" werden auf "Final" gesetzt und Einsatz-Mails an die Spieler versendet.\n\nFortfahren?',
    ui.ButtonSet.YES_NO
  );
  if (antwort !== ui.Button.YES) return;

  PropertiesService.getScriptProperties().setProperty('SUPPRESS_NOTIFICATION', 'true');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureCanonicalSheetNames(ss);
  const saisonSheet = ss.getSheetByName(SHEET_NAMES.SAISON);
  if (!saisonSheet) {
    PropertiesService.getScriptProperties().deleteProperty('SUPPRESS_NOTIFICATION');
    ui.alert('Fehler', 'Saison-Sheet nicht gefunden.', ui.ButtonSet.OK);
    return;
  }

  setSaisonLayoutFromSheet(saisonSheet);
  const lastRow = saisonSheet.getLastRow();
  let count = 0;
  for (let row = 2; row <= lastRow; row++) {
    const statusCell = saisonSheet.getRange(row, saisonStatusCol());
    if (String(statusCell.getValue()).trim() === 'Geplant') {
      const gegner = String(saisonSheet.getRange(row, saisonGegnerCol()).getValue() || '').trim();
      if (gegner) {
        statusCell.setValue('Final');
        count++;
      }
    }
  }

  PropertiesService.getScriptProperties().deleteProperty('SUPPRESS_NOTIFICATION');

  // Den Debounce-Timer legt der host-eigene onEdit-Trigger an (wie bei jeder
  // Bearbeitung), damit auch die Änderungs-Mail vom Host-Konto kommt.
  enqueueMailJob('einsatz');
  ui.alert('Fertig', `${count} Spieltermine finalisiert. Die Einsatz-Mails werden innerhalb einer Minute versendet.`, ui.ButtonSet.OK);
}

function autorisiere(): void {
  ScriptApp.getProjectTriggers();
  cleanupTriggers();
  ensureOnEditTrigger();
}
