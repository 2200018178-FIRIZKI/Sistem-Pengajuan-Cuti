// suratKeluar.gs
// CRUD dan helper untuk Surat Keluar

const HEADERS_SURAT_KELUAR = ['ID', 'Tanggal', 'Nomor Surat', 'Perihal', 'Tujuan', 'File URL', 'Status'];

function getSuratKeluar(searchTerm, startDate, endDate, page, limit) {
  try {
    const sheet = ensureSheetWithHeaders('Surat Keluar', HEADERS_SURAT_KELUAR);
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
      tujuan: row[4] || '',
      fileUrl: row[5] || '',
      status: row[6] || ''
    }));
    return { data: result, totalCount: totalCount };
  } catch (error) {
    Logger.log(error);
    return { data: [], totalCount: 0 };
  }
}

function addSuratKeluar(data) {
  try {
    const validationErrors = validateSuratKeluar(data);
    if (validationErrors.length > 0) {
      return { success: false, error: validationErrors.join(', ') };
    }
    const sheet = ensureSheetWithHeaders('Surat Keluar', HEADERS_SURAT_KELUAR);
    const id = generateNextId('SK', 'Surat Keluar');
    const timestamp = new Date();
    sheet.appendRow([
      id, timestamp, data.nomorSurat, data.perihal, data.tujuan, data.fileUrl, 'Terkirim'
    ]);
    const lastRow = sheet.getLastRow();
    const newRowValues = sheet.getRange(lastRow, 1, 1, sheet.getLastColumn()).getValues()[0];
    const newSuratData = {
      id: newRowValues[0],
      tanggal: formatDate(newRowValues[1]),
      nomorSurat: newRowValues[2],
      perihal: newRowValues[3],
      tujuan: newRowValues[4],
      fileUrl: newRowValues[5],
      status: newRowValues[6]
    };
    return { success: true, data: newSuratData };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function updateSuratKeluar(data, id) {
  try {
    const sheet = ensureSheetWithHeaders('Surat Keluar', HEADERS_SURAT_KELUAR);
    if (sheet.getLastRow() <= 1) return { success: false, error: 'Tidak ada data untuk diperbarui' };
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === id) {
        const rowIndex = i + 2;
        sheet.getRange(rowIndex, 3).setValue(data.nomorSurat);
        sheet.getRange(rowIndex, 4).setValue(data.perihal);
        sheet.getRange(rowIndex, 5).setValue(data.tujuan);
        sheet.getRange(rowIndex, 6).setValue(data.fileUrl);
        sheet.getRange(rowIndex, 7).setValue(data.status);
        return { success: true };
      }
    }
    return { success: false, error: 'Surat tidak ditemukan' };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function deleteSuratKeluar(id) {
  try {
    const sheet = ensureSheetWithHeaders('Surat Keluar', HEADERS_SURAT_KELUAR);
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

function getSuratKeluarById(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Surat Keluar');
    if (!sheet) {
      Logger.log('Error: Sheet "Surat Keluar" tidak ditemukan.');
      return null;
    }
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === id) {
        return {
          id: values[i][0],
          tanggal: formatDate(values[i][1]),
          nomorSurat: values[i][2],
          perihal: values[i][3],
          tujuan: values[i][4],
          fileUrl: values[i][5],
          status: values[i][6]
        };
      }
    }
    return null;
  } catch (error) {
    Logger.log(error);
    return null;
  }
}

function validateSuratKeluar(data) {
  const errors = [];
  if (!data.nomorSurat || data.nomorSurat.trim() === '') errors.push('Nomor surat harus diisi');
  if (!data.perihal || data.perihal.trim() === '') errors.push('Perihal harus diisi');
  if (!data.tujuan || data.tujuan.trim() === '') errors.push('Tujuan harus diisi');
  return errors;
}
