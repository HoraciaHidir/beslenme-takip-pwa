// Kurulum:
// 1. Google Sheets'te Uzantılar -> Apps Script açın ve bu kodu yapıştırıp kaydedin.
// 2. Sağ üstten Dağıt -> Yeni dağıtım -> Tür: Web uygulaması seçin.
// 3. Çalıştıran: Ben | Erişimi olanlar: Herkes yapıp Dağıt'a basın ve URL'yi PWA Ayarlar'a yapıştırın.

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var d = JSON.parse(raw);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Tarih',
        'Saat',
        'Kategori',
        'Öğe',
        'Kalori',
        'Protein',
        'Karb',
        'Yağ',
        'Aktif Spor',
        'Not'
      ]);
    }

    sheet.appendRow([
      d.tarih || '',
      d.saat || '',
      d.kategori || '',
      d.oge || '',
      Number(d.kalori) || 0,
      Number(d.protein) || 0,
      Number(d.karb) || 0,
      Number(d.yag) || 0,
      Number(d.aktifSpor) || 0,
      d.not || ''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
