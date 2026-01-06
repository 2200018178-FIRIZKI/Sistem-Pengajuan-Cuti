// suratMasuk.gs
// CRUD dan helper untuk Surat Masuk

const HEADERS_PENGAJUAN_SURAT = [
  'ID',
  'Tanggal',
  'Nama',
  'Jenis Surat',
  'Tanggal Mulai',
  'Tanggal Selesai',
  'Alasan',
  'File URL',
  'Status',
  'Catatan Admin'
];

function getSuratMasuk(searchTerm, startDate, endDate, page, limit) {
  try {
    const sheet = ensureSheetWithHeaders('Pengajuan Surat', HEADERS_PENGAJUAN_SURAT);
    if (sheet.getLastRow() <= 1) {
      return { data: [], totalCount: 0 };
    }
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    let filteredValues = values;
    if (searchTerm) {
      filteredValues = filteredValues.filter(row => {
        return row.some(cell => {
          if (cell === null || cell === undefined) return false;
          return cell.toString().toLowerCase().includes(searchTerm.toLowerCase());
        });
      });
    }
    if (startDate || endDate) {
      const start = startDate ? new Date(startDate) : new Date(0);
      const end = endDate ? new Date(new Date(endDate).getTime() + 24 * 60 * 60 * 1000) : new Date();
      filteredValues = filteredValues.filter(row => {
        const rowDate = new Date(row[1]);
        return rowDate >= start && rowDate < end;
      });
    }
    const totalCount = filteredValues.length;
    const startIndex = (page - 1) * limit;
    const endIndex = startIndex + limit;
    const paginatedValues = filteredValues.slice(startIndex, endIndex);
    const result = paginatedValues.map(row => ({
      id: row[0] || '',
      tanggal: formatDate(row[1]),
      nomorSurat: row[2] || '',
      perihal: row[3] || '',
      pengirim: row[4] || '',
      tujuan: row[5] || '',
      fileUrl: row[6] || '',
      status: row[7] || ''
    }));
    return { data: result, totalCount: totalCount };
  } catch (error) {
    Logger.log(error);
    return { data: [], totalCount: 0 };
  }
}

function addSuratMasuk(data) {
  try {
    const validationErrors = validateSuratMasuk(data);
    if (validationErrors.length > 0) {
      return { success: false, error: validationErrors.join(', ') };
    }
    const sheet = ensureSheetWithHeaders('Pengajuan Surat', HEADERS_PENGAJUAN_SURAT);
    const id = generateNextId('SM', 'Pengajuan Surat');
    const timestamp = new Date();
    sheet.appendRow([
      id, timestamp, data.nomorSurat, data.perihal, data.pengirim, data.tujuan, data.fileUrl, 'Menunggu', '', ''
    ]);
    const lastRow = sheet.getLastRow();
    const newRowValues = sheet.getRange(lastRow, 1, 1, sheet.getLastColumn()).getValues()[0];
    const newSuratData = {
      id: newRowValues[0],
      tanggal: formatDate(newRowValues[1]),
      nomorSurat: newRowValues[2],
      perihal: newRowValues[3],
      pengirim: newRowValues[4],
      tujuan: newRowValues[5],
      fileUrl: newRowValues[6],
      status: newRowValues[7]
    };
    return { success: true, data: newSuratData };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function updateSuratMasuk(data, id) {
  try {
    const sheet = ensureSheetWithHeaders('Pengajuan Surat', HEADERS_PENGAJUAN_SURAT);
    if (sheet.getLastRow() <= 1) return { success: false, error: 'Tidak ada data untuk diperbarui' };
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === id) {
        const rowIndex = i + 2;
        sheet.getRange(rowIndex, 3).setValue(data.nomorSurat);
        sheet.getRange(rowIndex, 4).setValue(data.perihal);
        sheet.getRange(rowIndex, 5).setValue(data.pengirim);
        sheet.getRange(rowIndex, 6).setValue(data.tujuan);
        sheet.getRange(rowIndex, 7).setValue(data.fileUrl);
        sheet.getRange(rowIndex, 8).setValue(data.status);
        return { success: true };
      }
    }
    return { success: false, error: 'Surat tidak ditemukan' };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function deleteSuratMasuk(id) {
  try {
    const sheet = ensureSheetWithHeaders('Pengajuan Surat', HEADERS_PENGAJUAN_SURAT);
    if (sheet.getLastRow() <= 1) return { success: false, error: 'Tidak ada data untuk dihapus' };
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === id) {
        const rowIndex = i + 2;
        sheet.deleteRow(rowIndex);
        return { success: true };
      }
    }
    return { success: false, error: 'Surat tidak ditemukan' };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function getSuratMasukById(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pengajuan Surat');
    if (!sheet) return null;
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === id) {
        return {
          id: values[i][0],
          tanggal: formatDate(values[i][1]),
          nomorSurat: values[i][2],
          perihal: values[i][3],
          pengirim: values[i][4],
          tujuan: values[i][5],
          fileUrl: values[i][6],
          status: values[i][7]
        };
      }
    }
    return null;
  } catch (error) {
    Logger.log(error);
    return null;
  }
}

function forwardSurat(id, tujuanEmail, pesan, fileUrl) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pengajuan Surat');
    if (!sheet) {
      return { success: false, error: 'Sheet Pengajuan Surat tidak ditemukan' };
    }
    const suratData = getSuratMasukById(id);
    if (!suratData) {
      return { success: false, error: 'Surat tidak ditemukan' };
    }
    const subject = `Forward: ${suratData.perihal} - ${suratData.nomorSurat}`;
    const body = `Surat diteruskan kepada ${tujuanEmail}.\nPerihal: ${suratData.perihal}\nNomor Surat: ${suratData.nomorSurat}\nPengirim: ${suratData.pengirim}\nTujuan: ${suratData.tujuan}\nPesan: ${pesan}`;
    let advancedArgs = {};
    if (fileUrl) {
      try {
        const fileId = fileUrl.match(/[-\w]{25,}/);
        if (fileId && fileId[0]) {
          const file = DriveApp.getFileById(fileId[0]);
          advancedArgs.attachments = [file.getBlob()];
        }
      } catch (e) {
        Logger.log('Gagal melampirkan file: ' + e.toString());
      }
    }
    MailApp.sendEmail(tujuanEmail, subject, body, advancedArgs);
    saveRiwayatPengiriman(
      id,
      getCurrentUser().username,
      tujuanEmail,
      suratData.perihal,
      pesan,
      'Terkirim'
    );
    return { success: true };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function submitCuti(data) {
  const user = getCurrentUser();
  if (!user) {
    throw new Error('User belum login');
  }
  const sheet = ensureSheetWithHeaders('Pengajuan Surat', HEADERS_PENGAJUAN_SURAT);
  const id = 'PG-' + Date.now();
  sheet.appendRow([
    id,
    user.username,
    user.nama,
    data.jenisCuti,
    new Date(data.tglMulai),
    new Date(data.tglSelesai),
    data.alasan,
    data.fileUrl || '',
    'Menunggu',
    '',
    ''
  ]);
  return { success: true };
}

function validateSuratMasuk(data) {
  const errors = [];
  if (!data.nomorSurat || data.nomorSurat.trim() === '') errors.push('Nomor surat harus diisi');
  if (!data.perihal || data.perihal.trim() === '') errors.push('Perihal harus diisi');
  if (!data.pengirim || data.pengirim.trim() === '') errors.push('Pengirim harus diisi');
  if (!data.tujuan || data.tujuan.trim() === '') errors.push('Tujuan harus diisi');
  return errors;
}
