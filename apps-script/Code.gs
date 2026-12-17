// Web app que recebe cada selfie do check-in e grava uma linha na planilha.
// Planilha: Check-in de Entrega - Registros
const SHEET_ID = '1O2aAmE5NdcvNr5OQH9hSEfk9EWbEwsJn_xegvs-7Y1o';
const FOLDER_NAME = 'Check-in fotos';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const folder = getFolder_();

    // foto vem como dataURL "data:image/jpeg;base64,...."
    const b64 = String(data.foto || '').split(',')[1];
    if (!b64) throw new Error('sem foto');
    const nome = 'checkin_' + (data.placa || 'semplaca') + '_' + Date.now() + '.jpg';
    const file = folder.createFile(
      Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', nome)
    );
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const imgUrl = 'https://lh3.googleusercontent.com/d/' + file.getId();

    const lat = data.lat, lon = data.lon;
    const mapa = (lat && lon) ? 'https://maps.google.com/?q=' + lat + ',' + lon : '';

    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
    sheet.appendRow([
      new Date(),
      data.placa || '',
      lat || '',
      lon || '',
      mapa,
      '=IMAGE("' + imgUrl + '")'
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, erro: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
