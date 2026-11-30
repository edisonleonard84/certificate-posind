// Google Apps Script Backend untuk Database Sertifikat Digital dan Login
// Otomatis membuat sheet "DataSertifikat" jika belum ada

const SHEET_NAME = 'DataSertifikat';
const HEADERS = [
  'nomor', 'nama', 'nippos', 'keterangan', 
  'labelNilai', 'nilai', 'tanggal', 'jabatan', 
  'pejabat', 'title', 'intro', 'updatedAt'
];

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#192a4e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'list';
    if (action === 'authCheck') {
      return jsonResponse({ status: 'success', authEnabled: true });
    }

    const user = getAuthenticatedUser(e && e.parameter ? e.parameter.token : '');
    if (!user) {
      return jsonResponse({ status: 'unauthorized', message: 'Sesi login berakhir. Silakan masuk kembali.' });
    }

    const sheet = getOrCreateSheet();
    const rows = sheet.getDataRange().getValues();
    if (rows.length <= 1) {
      return jsonResponse({ status: 'success', data: [] });
    }
    const headers = rows[0];
    const data = rows.slice(1).map(row => {
      let obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] !== undefined ? String(row[i]) : ''; });
      return obj;
    });

    // Mendukung pemanggilan spesifik berdasarkan Nomor Sertifikat (?action=getByNo&no=...)
    if (action === 'getByNo') {
      const targetNo = String(e.parameter.no || '').trim().toLowerCase();
      const found = data.find(item => String(item.nomor || '').trim().toLowerCase() === targetNo);
      if (found) {
        return jsonResponse({ status: 'success', found: true, record: found });
      }
      return jsonResponse({ status: 'success', found: false, message: 'Nomor sertifikat tidak ditemukan' });
    }

    return jsonResponse({ status: 'success', data: data });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action || 'upsert';

    if (action === 'login') {
      const username = String(payload.username || '').trim();
      const password = String(payload.password || '');
      const usersSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('users');
      if (!username || !password || !usersSheet) {
        return jsonResponse({ status: 'error', message: 'Username atau password tidak valid' });
      }

      const userRows = usersSheet.getDataRange().getDisplayValues();
      const userHeaders = userRows.length ? userRows[0].map(value => String(value).trim().toLowerCase()) : [];
      const usernameColumn = userHeaders.indexOf('username');
      const passwordColumn = userHeaders.indexOf('password');
      const displayNameColumn = userHeaders.indexOf('displayname');
      const roleColumn = userHeaders.indexOf('role_user');
      if ([usernameColumn, passwordColumn, displayNameColumn, roleColumn].some(index => index < 0)) {
        return jsonResponse({ status: 'error', message: 'Username atau password tidak valid' });
      }

      let authenticatedUser = null;
      for (let i = 1; i < userRows.length; i++) {
        if (String(userRows[i][usernameColumn]).trim() === username &&
            String(userRows[i][passwordColumn]) === password) {
          authenticatedUser = {
            username: username,
            displayName: String(userRows[i][displayNameColumn]).trim(),
            role: String(userRows[i][roleColumn]).trim()
          };
          break;
        }
      }
      if (!authenticatedUser) {
        return jsonResponse({ status: 'error', message: 'Username atau password tidak valid' });
      }

      const token = Utilities.getUuid();
      CacheService.getScriptCache().put('cert_session_' + token, JSON.stringify(authenticatedUser), 21600);
      return jsonResponse({ status: 'success', token: token, user: authenticatedUser });
    }

    if (action === 'logout') {
      CacheService.getScriptCache().remove('cert_session_' + String(payload.token || ''));
      return jsonResponse({ status: 'success' });
    }

    const user = getAuthenticatedUser(payload.token);
    if (!user) {
      return jsonResponse({ status: 'unauthorized', message: 'Sesi login berakhir. Silakan masuk kembali.' });
    }

    const sheet = getOrCreateSheet();
    const rows = sheet.getDataRange().getValues();
    
    if (action === 'delete') {
      const targetNomor = String(payload.nomor || '').trim();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === targetNomor) {
          sheet.deleteRow(i + 1);
          return jsonResponse({ status: 'success', message: 'Data berhasil dihapus' });
        }
      }
      return jsonResponse({ status: 'error', message: 'Nomor sertifikat tidak ditemukan' });
    }

    // Action: upsert (Create atau Update berdasarkan Nomor Sertifikat)
    const record = payload.data || {};
    record.updatedAt = new Date().toISOString();
    const rowValues = HEADERS.map(h => record[h] !== undefined ? record[h] : '');
    
    let existingRowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(record.nomor).trim()) {
        existingRowIndex = i + 1;
        break;
      }
    }

    if (existingRowIndex > 0) {
      sheet.getRange(existingRowIndex, 1, 1, HEADERS.length).setValues([rowValues]);
      return jsonResponse({ status: 'success', message: 'Data diperbarui di Google Sheets' });
    } else {
      sheet.appendRow(rowValues);
      return jsonResponse({ status: 'success', message: 'Data baru ditambahkan ke Google Sheets' });
    }
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function getAuthenticatedUser(token) {
  if (!token) return null;
  const cachedUser = CacheService.getScriptCache().get('cert_session_' + String(token));
  return cachedUser ? JSON.parse(cachedUser) : null;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}