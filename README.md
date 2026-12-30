# PELACAK-JADWAL-LARI-DIRA-2027
function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0] && !row[1]) continue;
    rows.push({
      rowNumber: i + 1,
      tanggal: formatDate(row[0]),
      jenisLatihan: String(row[1] || ''),
      targetJarak: Number(row[2]) || 0,
      targetPace: String(row[3] || ''),
      jarakAktual: Number(row[4]) || 0,
      durasi: Number(row[5]) || 0,
      paceAktual: String(row[6] || ''),
      status: String(row[7] || 'Terjadwal')
    });
  }

  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: rows }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const payload = JSON.parse(e.postData.contents);
  const action = payload.action;

  if (action === 'add') {
    const item = payload.item;
    sheet.appendRow([
      item.tanggal,
      item.jenisLatihan,
      item.targetJarak,
      item.targetPace,
      item.jarakAktual || '',
      item.durasi || '',
      item.paceAktual || '',
      item.status || 'Terjadwal'
    ]);
    return responseJSON({ status: 'success', message: 'Ditambahkan' });
  }

  if (action === 'update') {
    const item = payload.item;
    const rowNum = Number(item.rowNumber);
    if (rowNum > 1) {
      sheet.getRange(rowNum, 1, 1, 8).setValues([[
        item.tanggal,
        item.jenisLatihan,
        item.targetJarak,
        item.targetPace,
        item.jarakAktual || '',
        item.durasi || '',
        item.paceAktual || '',
        item.status
      ]]);
    }
    return responseJSON({ status: 'success', message: 'Diperbarui' });
  }

  if (action === 'delete') {
    const rowNum = Number(payload.rowNumber);
    if (rowNum > 1) {
      sheet.deleteRow(rowNum);
    }
    return responseJSON({ status: 'success', message: 'Dihapus' });
  }

  return responseJSON({ status: 'error', message: 'Aksi tidak dikenal' });
}

function formatDate(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val || '');
}

function responseJSON(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
