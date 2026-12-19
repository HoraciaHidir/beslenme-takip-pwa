// Kurulum:
// 1. Google Sheets'te Uzantılar -> Apps Komut Dosyası açın ve bu kodu yapıştırıp kaydedin.
// 2. Sağ üstten Dağıt -> Yeni dağıtım -> Tür: Web uygulaması seçin.
// 3. Çalıştıran: Ben | Erişimi olanlar: Herkes yapıp Dağıt'a basın ve URL'yi PWA Ayarlar'a yapıştırın.

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return jsonOut_({ status: 'ok', service: 'beslenme-takip' });
}

function ensureHeaders_(sheet) {
  var headers = [
    'Tarih',
    'Saat',
    'Kategori',
    'Öğe',
    'Kalori',
    'Protein',
    'Karb',
    'Yağ',
    'Aktif Spor',
    'Not',
    'ID'
  ];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    return;
  }
  var idHeader = String(sheet.getRange(1, 11).getValue() || '').trim();
  if (!idHeader) {
    sheet.getRange(1, 11).setValue('ID');
  }
}

function normDate_(val, tz) {
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  return String(val || '').trim();
}

function normTime_(val, tz) {
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'HH:mm');
  return String(val || '').trim();
}

function numClose_(a, b) {
  return Math.abs((Number(a) || 0) - (Number(b) || 0)) < 0.05;
}

function deleteMatchingRow_(sheet, d) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;

  var numCols = Math.max(sheet.getLastColumn(), 11);
  var values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  var targetId = String(d.id || '').trim();

  // Öncelik: benzersiz ID eşleşmesi (en alttan yukarı)
  if (targetId) {
    for (var i = values.length - 1; i >= 0; i--) {
      if (String(values[i][10] || '').trim() === targetId) {
        sheet.deleteRow(i + 2);
        return true;
      }
    }
  }

  // Fallback: ID'siz eski kayıtlar için alan eşleşmesi
  var tz = sheet.getParent().getSpreadsheetTimeZone() || 'Europe/Istanbul';
  var tDate = String(d.tarih || '').trim();
  var tTime = String(d.saat || '').trim();
  var tCat = String(d.kategori || '').trim();
  var tItem = String(d.oge || '').trim();
  var tNote = String(d.not || '').trim();

  for (var j = values.length - 1; j >= 0; j--) {
    var row = values[j];
    if (
      normDate_(row[0], tz) === tDate &&
      normTime_(row[1], tz) === tTime &&
      String(row[2] || '').trim() === tCat &&
      String(row[3] || '').trim() === tItem &&
      numClose_(row[4], d.kalori) &&
      numClose_(row[5], d.protein) &&
      numClose_(row[6], d.karb) &&
      numClose_(row[7], d.yag) &&
      numClose_(row[8], d.aktifSpor) &&
      String(row[9] || '').trim() === tNote
    ) {
      sheet.deleteRow(j + 2);
      return true;
    }
  }

  return false;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var d = JSON.parse(raw);

    if (d.action === 'delete') {
      return jsonOut_({ status: 'ok', deleted: deleteMatchingRow_(sheet, d) });
    }

    ensureHeaders_(sheet);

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
      d.not || '',
      d.id || ''
    ]);

    return jsonOut_({ status: 'ok' });
  } catch (err) {
    return jsonOut_({ status: 'error', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}
