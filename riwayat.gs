// riwayat.gs
// Fungsi riwayat pengiriman surat

function createRiwayatSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Riwayat Pengiriman');
  if (!sheet) {
    sheet = ss.insertSheet('Riwayat Pengiriman');
    sheet.getRange(1, 1, 1, 8).setValues([[
      'ID', 'ID Surat Asli', 'Tanggal Pengiriman', 'Pengirim', 'Penerima', 'Perihal', 'Pesan Tambahan', 'Status'
    ]]);
  }
  return sheet;
}

function saveRiwayatPengiriman(suratId, pengirim, penerima, perihal, pesanTambahan, status) {
  try {
    const sheet = ensureSheetWithHeaders('Riwayat Pengiriman', HEADERS_RIWAYAT_PENGIRIMAN);
    const id = generateNextId('RP', 'Riwayat Pengiriman');
    sheet.appendRow([
      id,                    // ID
      suratId,               // ID Surat Asli
      new Date(),            // Tanggal Pengiriman
      pengirim,              // Pengirim
      penerima,              // Penerima
      perihal,               // Perihal
      pesanTambahan,         // Pesan Tambahan
      status                 // Status
    ]);
    return { success: true, id: id };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function getRiwayatPengiriman(searchTerm, startDate, endDate, page, limit) {
  try {
    const sheet = ensureSheetWithHeaders('Riwayat Pengiriman', HEADERS_RIWAYAT_PENGIRIMAN);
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
        const rowDate = new Date(row[2]);
        return rowDate >= start && rowDate < end;
      });
    }
    const totalCount = filteredValues.length;
    const startIndex = (page - 1) * limit;
    const endIndex = startIndex + limit;
    const paginatedValues = filteredValues.slice(startIndex, endIndex);
    const result = paginatedValues.map(row => ({
      id: row[0] || '',
      idSuratAsli: row[1] || '',
      tanggalPengiriman: formatDate(row[2]),
      pengirim: row[3] || '',
      penerima: row[4] || '',
      perihal: row[5] || '',
      pesanTambahan: row[6] || '',
      status: row[7] || ''
    }));
    return { data: result, totalCount: totalCount };
  } catch (error) {
    Logger.log(error);
    return { data: [], totalCount: 0 };
  }
}

function getRiwayatById(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Riwayat Pengiriman');
    if (!sheet) return null;
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === id) {
        return {
          id: values[i][0],
          idSuratAsli: values[i][1],
          tanggalPengiriman: formatDate(values[i][2]),
          pengirim: values[i][3],
          penerima: values[i][4],
          perihal: values[i][5],
          pesanTambahan: values[i][6],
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
