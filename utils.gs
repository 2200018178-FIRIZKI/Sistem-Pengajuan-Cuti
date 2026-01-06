// utils.gs
// Fungsi utilitas (format, id, dsb)

// Header untuk sheet Referensi
var HEADERS_REFERENSI = [
  'Tujuan', // value
  'Email'   // email
];

function ensureSheetWithHeaders(sheetName, headers) {
  if (!headers || !Array.isArray(headers) || headers.length === 0) {
    throw new Error('Parameter headers untuk sheet "' + sheetName + '" tidak boleh kosong atau undefined!');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    Logger.log(`Sheet '${sheetName}' berhasil dibuat dengan header.`);
    return sheet;
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    Logger.log(`Header berhasil ditambahkan ke sheet kosong '${sheetName}'.`);
  }
  return sheet;
}

function formatDate(dateObject) {
  if (!dateObject) return '';
  if (typeof dateObject === 'string') {
    dateObject = new Date(dateObject);
  }
  const d = new Date(dateObject);
  const year = d.getFullYear();
  const month = ('0' + (d.getMonth() + 1)).slice(-2);
  const day = ('0' + d.getDate()).slice(-2);
  return year + '-' + month + '-' + day;
}

function generateNextId(prefix, sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return prefix + "-001";
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return prefix + "-001";
    const lastId = sheet.getRange(lastRow, 1).getValue();
    if (!lastId) return prefix + "-001";
    const parts = lastId.split('-');
    let lastNumber = 0;
    if (parts.length > 1) lastNumber = parseInt(parts[1], 10);
    const nextNumber = lastNumber + 1;
    const paddedNumber = String(nextNumber).padStart(3, '0');
    return prefix + "-" + paddedNumber;
  } catch (error) {
    Logger.log('Error generating ID: ' + error.toString());
    return prefix + "-" + new Date().getTime();
  }
}

function getTujuanOptions() {
  try {
    const sheet = ensureSheetWithHeaders('Referensi', HEADERS_REFERENSI);
    if (sheet.getLastRow() <= 1) {
      return [
        { value: 'direktur', label: 'Direktur', email: 'direktur@example.com' },
        { value: 'kepala-divisi', label: 'Kepala Divisi', email: 'kadiv@example.com' },
        { value: 'manajer', label: 'Manajer', email: 'manager@example.com' },
        { value: 'staff', label: 'Staff', email: 'staff@example.com' }
      ];
    }
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    return values.map(row => ({
      value: row[0],
      label: row[0],
      email: row[1]
    }));
  } catch (error) {
    Logger.log(error);
    return [];
  }
}

function getFileBlobForForward(fileUrl) {
  try {
    if (!fileUrl) return null;
    const fileId = fileUrl.match(/[-\w]{25,}/);
    if (fileId && fileId[0]) {
      const file = DriveApp.getFileById(fileId[0]);
      return file.getBlob();
    }
    return null;
  } catch (error) {
    Logger.log(error);
    return null;
  }
}

function getFileById(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const suratMasukSheet = ss.getSheetByName('Surat Masuk');
    const suratKeluarSheet = ss.getSheetByName('Surat Keluar');
    if (suratMasukSheet) {
      const masukRange = suratMasukSheet.getRange(2, 1, suratMasukSheet.getLastRow() - 1, suratMasukSheet.getLastColumn());
      const masukValues = masukRange.getValues();
      for (let i = 0; i < masukValues.length; i++) {
        if (masukValues[i][0] === id) {
          return {
            id: masukValues[i][0],
            tanggal: formatDate(masukValues[i][1]),
            nomorSurat: masukValues[i][2],
            perihal: masukValues[i][3],
            pengirim: masukValues[i][4],
            tujuan: masukValues[i][5],
            fileUrl: masukValues[i][6]
          };
        }
      }
    }
    if (suratKeluarSheet) {
      const keluarRange = suratKeluarSheet.getRange(2, 1, suratKeluarSheet.getLastRow() - 1, suratKeluarSheet.getLastColumn());
      const keluarValues = keluarRange.getValues();
      for (let i = 0; i < keluarValues.length; i++) {
        if (keluarValues[i][0] === id) {
          return {
            id: keluarValues[i][0],
            tanggal: formatDate(keluarValues[i][1]),
            nomorSurat: keluarValues[i][2],
            perihal: keluarValues[i][3],
            tujuan: keluarValues[i][4],
            fileUrl: keluarValues[i][5]
          };
        }
      }
    }
    return null;
  } catch (error) {
    Logger.log(error);
    return null;
  }
}

function uploadFileToDrive(folderName, fileName, fileData) {
  try {
    let folder;
    const folders = DriveApp.getFoldersByName(folderName);
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(folderName);
    }
    const blob = Utilities.newBlob(Utilities.base64Decode(fileData), MimeType.PDF, fileName);
    const file = folder.createFile(blob);
    return file.getUrl();
  } catch (error) {
    Logger.log(error);
    return null;
  }
}

function exportToExcel(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return { success: false, error: 'Sheet tidak ditemukan' };
    }
    const url = ss.getUrl();
    const gid = sheet.getSheetId();
    const exportUrl = url.replace(/\/edit.*$/, '/export?format=xlsx&gid=' + gid);
    return { success: true, url: exportUrl };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

// Tambahkan fungsi utilitas di sini
