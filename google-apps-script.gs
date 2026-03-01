/**
 * Google Apps Script per ricevere prenotazioni dalla Web App
 * 1) Crea un Google Sheet e rinomina il primo foglio in "Prenotazioni"
 * 2) Incolla questo codice in Extensions > Apps Script
 * 3) Deploy > New deployment > Web app
 * 4) Execute as: Me, Who has access: Anyone
 * 5) Copia l'URL pubblicato e sostituisci YOUR_GOOGLE_SCRIPT_URL nel file HTML
 */

function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Prenotazioni');
    if (!sheet) {
      throw new Error('Foglio "Prenotazioni" non trovato');
    }

    const data = JSON.parse(e.postData.contents);

    // Intestazioni automatiche se il foglio è vuoto
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Timestamp',
        'Nome Atleta',
        'Telefono Genitore',
        'Email',
        'Anno',
        'Note',
        'Date Allenamento',
        'Orario',
      ]);
    }

    sheet.appendRow([
      new Date(),
      data.athleteName || '',
      data.parentPhone || '',
      data.email || '',
      data.birthYear || '',
      data.notes || '',
      (data.trainingDates || []).join(', '),
      data.trainingTime || '',
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, message: 'Salvataggio completato' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
