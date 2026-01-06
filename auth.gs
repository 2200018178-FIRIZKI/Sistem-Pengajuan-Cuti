// auth.gs
// Fungsi login, logout, dan manajemen user

function checkUserSession() {
  try {
    const cache = CacheService.getUserCache();
    const sessionId = cache.get('userSession');
    if (!sessionId) {
      return null;
    }
    const sessionData = JSON.parse(sessionId);
    return sessionData;
  } catch (error) {
    Logger.log('Error checking user session (cache mungkin rusak): ' + error.toString());
    return null;
  }
}

function isFirstTimeSetup() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pengguna');
    if (!sheet || sheet.getLastRow() <= 1) {
      return true;
    }
    return false;
  } catch (e) {
    Logger.log('Error checking first time setup: ' + e.toString());
    return true;
  }
}

function performFirstTimeSetup() {
  try {
    const defaultAdmin = {
      username: 'admin',
      password: 'admin123',
      nama: 'Administrator Sistem',
      email: 'admin@sistem.com'
    };
    const hashedPassword = hashPassword(defaultAdmin.password);
    const sheet = ensureSheetWithHeaders('Pengguna', HEADERS_PENGGUNA);
    if (sheet.getLastRow() > 1) {
      return { success: true };
    }
    sheet.appendRow([
      defaultAdmin.username,
      hashedPassword,
      defaultAdmin.email,
      defaultAdmin.nama
    ]);
    Logger.log('Setup awal berhasil. Username: ' + defaultAdmin.username + ', Password: ' + defaultAdmin.password);
    const referensiSheet = ensureSheetWithHeaders('Referensi', HEADERS_REFERENSI);
    if (referensiSheet.getLastRow() === 1) {
      referensiSheet.appendRow(['Direktur', 'direktur@example.com']);
      referensiSheet.appendRow(['Kepala Divisi', 'kadiv@example.com']);
      referensiSheet.appendRow(['Manajer', 'manager@example.com']);
      referensiSheet.appendRow(['Staff', 'staff@example.com']);
    }
    return { success: true };
  } catch (error) {
    Logger.log('Error during first time setup: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

function hashPassword(password) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password)
    .map(function(byte) {
      return ('0' + (byte & 0xFF).toString(16)).slice(-2);
    })
    .join('');
}

function doLogin(username, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pengguna');
    if (!sheet) {
      return { success: false, error: 'Sheet Pengguna tidak ditemukan' };
    }
    const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const values = range.getValues();
    let userData = null;
    for (let i = 0; i < values.length; i++) {
      if (values[i][0] === username) {
        userData = {
          username: values[i][0],
          password: values[i][1],
          email: values[i][2] || '',
          nama: values[i][3] || '',
          role: values[i][4] || 'user'
        };
        break;
      }
    }
    if (!userData) {
      return { success: false, error: 'Username tidak ditemukan' };
    }
    const hashedInputPassword = hashPassword(password);
    if (userData.password !== hashedInputPassword) {
      return { success: false, error: 'Password salah' };
    }
    const cache = CacheService.getUserCache();
    const sessionData = {
      username: userData.username,
      email: userData.email,
      nama: userData.nama,
      role: userData.role,
      loginTime: new Date().getTime()
    };
    cache.put('userSession', JSON.stringify(sessionData), 86400);
    const baseUrl = ScriptApp.getService().getUrl();
    return {
      success: true,
      url: baseUrl,
      user: {
        username: userData.username,
        email: userData.email,
        nama: userData.nama
      }
    };
  } catch (error) {
    Logger.log('Error during login: ' + error.toString());
    return { success: false, error: 'Terjadi kesalahan saat login' };
  }
}

function doLogout() {
  try {
    const cache = CacheService.getUserCache();
    cache.remove('userSession');
    const redirectUrl = ScriptApp.getService().getUrl() + '?msg=logout_success';
    return {
      success: true,
      url: redirectUrl
    };
  } catch (error) {
    Logger.log('Error during logout: ' + error.toString());
    return { success: false, error: 'Terjadi kesalahan saat logout' };
  }
}

function getCurrentUser() {
  return checkUserSession();
}
