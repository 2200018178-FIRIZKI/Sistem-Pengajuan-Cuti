// main.gs
// Fungsi utama dan endpoint

function doGet(e) {
  const page = e && e.parameters && e.parameters.page ? e.parameters.page : null;
  const path = e && e.pathInfo ? e.pathInfo : null;

  // Prioritaskan file manifest dan service worker
  if (page === 'manifest' || path === 'manifest.json') {
    return ContentService.createTextOutput(JSON.stringify({
      "name": "Sistem Manajemen Surat",
      "short_name": "Manajemen Surat",
      "start_url": ScriptApp.getService().getUrl(),
      "display": "standalone",
      "background_color": "#f8f9fa",
      "theme_color": "#0d6efd",
      "orientation": "portrait-primary",
      "description": "Aplikasi web untuk mengelola surat masuk dan keluar.",
      "icons": [
        { "src": "https://via.placeholder.com/192.png/0d6efd/ffffff?text=SM", "sizes": "192x192", "type": "image/png", "purpose": "any maskable" },
        { "src": "https://via.placeholder.com/512.png/0d6efd/ffffff?text=SM", "sizes": "512x512", "type": "image/png" }
      ]
    })).setMimeType(ContentService.MimeType.JSON);
  }

  if (page === 'sw' || path === 'sw.js') {
    return ContentService.createTextOutput(`
      self.addEventListener('install', e => { e.waitUntil(caches.open('sms-v1').then(c => c.addAll(['/','/manifest.json']))); });
      self.addEventListener('fetch', e => { e.respondWith(caches.match(e.request).then(r => r || fetch(e.request))); });
    `).setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  // Cek setup pertama kali
  if (isFirstTimeSetup()) {
    const setupResult = performFirstTimeSetup();
    if (setupResult.success) {
      const loginUrl = ScriptApp.getService().getUrl() + '?setup=complete';
      return HtmlService.createHtmlOutput(
        `<script>window.top.location.href = '${loginUrl}';</script>`
      ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } else {
      return HtmlService.createHtmlOutput(
        `<h1>Kesalahan Setup Awal</h1><p>${setupResult.error}</p>`
      ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
  }

  // Cek login untuk halaman utama
  const user = checkUserSession();
  if (page === 'login' || !user) {
    return HtmlService.createHtmlOutputFromFile('Login')
      .setTitle('Login')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (user.role === 'admin') {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Dashboard Admin')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('user')
    .setTitle('Dashboard User')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const suratMasukSheet = ss.getSheetByName('Pengajuan Surat') || ss.insertSheet('Pengajuan Surat');
    const suratKeluarSheet = ss.getSheetByName('Surat Keluar') || ss.insertSheet('Surat Keluar');
    const suratMasukCount = suratMasukSheet.getLastRow() > 1 ? suratMasukSheet.getLastRow() - 1 : 0;
    const suratKeluarCount = suratKeluarSheet.getLastRow() > 1 ? suratKeluarSheet.getLastRow() - 1 : 0;
    const totalCount = suratMasukCount + suratKeluarCount;
    return {
      suratMasuk: suratMasukCount,
      suratKeluar: suratKeluarCount,
      total: totalCount
    };
  } catch (error) {
    Logger.log(error);
    return { error: error.toString() };
  }
}

function getChartData(year, month) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const suratMasukSheet = ss.getSheetByName('Pengajuan Surat');
    const suratKeluarSheet = ss.getSheetByName('Surat Keluar');
    if (!suratMasukSheet || !suratKeluarSheet) {
      return { error: 'Sheet not found' };
    }
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const suratMasukData = new Array(12).fill(0);
    const suratKeluarData = new Array(12).fill(0);
    const masukRange = suratMasukSheet.getRange(2, 1, suratMasukSheet.getLastRow() - 1, suratMasukSheet.getLastColumn());
    const masukValues = masukRange.getValues();
    masukValues.forEach(row => {
      const date = new Date(row[1]);
      if (date.getFullYear() === year) {
        const monthIndex = date.getMonth();
        if (month === null || month === undefined || monthIndex === month) {
          suratMasukData[monthIndex]++;
        }
      }
    });
    const keluarRange = suratKeluarSheet.getRange(2, 1, suratKeluarSheet.getLastRow() - 1, suratKeluarSheet.getLastColumn());
    const keluarValues = keluarRange.getValues();
    keluarValues.forEach(row => {
      const date = new Date(row[1]);
      if (date.getFullYear() === year) {
        const monthIndex = date.getMonth();
        if (month === null || month === undefined || monthIndex === month) {
          suratKeluarData[monthIndex]++;
        }
      }
    });
    return {
      months: month !== null && month !== undefined ? [months[month]] : months,
      suratMasuk: month !== null && month !== undefined ? [suratMasukData[month]] : suratMasukData,
      suratKeluar: month !== null && month !== undefined ? [suratKeluarData[month]] : suratKeluarData
    };
  } catch (error) {
    Logger.log(error);
    return { error: error.toString() };
  }
}
