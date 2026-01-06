// pengguna.gs
// CRUD dan helper untuk data pengguna

const HEADERS_PENGGUNA = ['Username', 'Password', 'Email', 'Nama Lengkap'];

function getUsers() {
  try {
    const sheet = ensureSheetWithHeaders('Pengguna', HEADERS_PENGGUNA);
    if (sheet.getLastRow() <= 1) {
      return [];
    }
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    return values.map(row => ({
      username: row[0] || '',
      email: row[2] || '',
      nama: row[3] || ''
    }));
  } catch (error) {
    Logger.log(error);
    return [];
  }
}

function addUser(userData) {
  try {
    const sheet = ensureSheetWithHeaders('Pengguna', HEADERS_PENGGUNA);
    const users = getUsers();
    if (users.some(user => user.username === userData.username)) {
      return { success: false, error: 'Username ini sudah terdaftar.' };
    }
    const hashedPassword = hashPassword(userData.password);
    sheet.appendRow([
      userData.username,
      hashedPassword,
      userData.email || '',
      userData.nama || ''
    ]);
    return { success: true };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}

function deleteUser(username) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pengguna');
    if (!sheet) return { success: false, error: 'Sheet Pengguna tidak ditemukan' };
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === username) {
        const rowIndex = i + 2;
        sheet.deleteRow(rowIndex);
        return { success: true };
      }
    }
    return { success: false, error: 'Pengguna tidak ditemukan' };
  } catch (error) {
    Logger.log(error);
    return { success: false, error: error.toString() };
  }
}
