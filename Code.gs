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

function numClose_(a, b) {
  var pa = typeof a === 'number' ? a : (Number(String(a || 0).replace(',', '.')) || 0);
  var pb = typeof b === 'number' ? b : (Number(String(b || 0).replace(',', '.')) || 0);
  return Math.abs(pa - pb) < 0.05;
}

function deleteMatchingRow_(sheet, d) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;

  var numCols = Math.max(sheet.getLastColumn(), 11);
  var range = sheet.getRange(2, 1, lastRow - 1, numCols);
  var values = range.getValues();
  var display = range.getDisplayValues();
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

  // Fallback: ID'siz eski kayıtlar için görünen tarih/saat + alan eşleşmesi
  var tDate = String(d.tarih || '').trim();
  var tTime = String(d.saat || '').trim();
  var tCat = String(d.kategori || '').trim();
  var tItem = String(d.oge || '').trim();
  var tNote = String(d.not || '').trim();

  for (var j = values.length - 1; j >= 0; j--) {
    var r = values[j];
    var disp = display[j];
    var rTime = String(disp[1] || '').trim();
    var timeOk = tTime ? rTime.indexOf(tTime) === 0 : rTime === '';
    if (
      String(disp[0] || '').trim() === tDate &&
      timeOk &&
      String(disp[2] || '').trim() === tCat &&
      String(disp[3] || '').trim() === tItem &&
      numClose_(r[4], d.kalori) &&
      numClose_(r[5], d.protein) &&
      numClose_(r[6], d.karb) &&
      numClose_(r[7], d.yag) &&
      numClose_(r[8], d.aktifSpor) &&
      String(disp[9] || '').trim() === tNote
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
