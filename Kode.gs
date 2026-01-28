/**
 * Dashboard Modern - Google Apps Script Backend
 * Template: SB Admin 2 Modern & Clean
 * Untuk menggunakan: 
 * 1. Copy kode ini ke Google Apps Script
 * 2. Update SPREADSHEET_ID dengan ID spreadsheet Anda
 * 3. Deploy sebagai Web App
 */

const CONFIG = {
  SHEETS: {
    DATA: 'Data',
    USERS: 'Users',
    SETTINGS: 'Settings',
    MASTER: 'Master_Plan',
    MASTER_ALT: 'Master Plan'
  },
  // Default security token
  SECURITY_TOKEN: PropertiesService.getScriptProperties().getProperty('SECURITY_TOKEN') || 'RAHASIA_DAPUR_PONSEL'
};

function getSS() {
  try {
    const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '1NOWeXge2FVBZvTFmB-DcWXJ6PjvK5wdRDJy6N_21WVE';
    
    // Coba ambil spreadsheet aktif jika terikat
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && ss.getId() === id) return ss;
    
    return SpreadsheetApp.openById(id);
  } catch (e) {
    console.error('getSS Error:', e.toString());
    throw new Error('Database (Spreadsheet) tidak dapat diakses. Cek ID dan Izin Anda.');
  }
}

// ============= WEB APP HANDLERS =============
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('MARKETING DASHBOARD - PURA PURA PONSEL')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// Handle POST requests for Web App mode
function doPost(e) {
  // 0. Proteksi jika request kosong
  if (!e || !e.postData || !e.postData.contents) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false, 
      message: 'No data provided'
    })).setMimeType(ContentService.MimeType.JSON);
  }

  try {
    const params = JSON.parse(e.postData.contents);
    
    // 1. Validasi Security Token
    const clientToken = params.token || params.auth; // Mendukung 'token' atau 'auth'
    if (clientToken !== CONFIG.SECURITY_TOKEN) {
      throw new Error('Unauthorized: Invalid security token');
    }

    const functionName = params.function;
    const parameters = params.parameters || [];
    
    let result;
    switch(functionName) {
      case 'getData': result = getData(...parameters); break;
      case 'saveMasterPlan': result = saveMasterPlan(...parameters); break;
      case 'deleteMasterPlan': result = deleteMasterPlan(...parameters); break;
      case 'getSettings': result = getSettings(...parameters); break;
      case 'updateSettings': result = updateSettings(...parameters); break;
      case 'getDashboardStats': result = getDashboardStats(...parameters); break;
      case 'getUserInfo': result = getUserInfo(...parameters); break;
      case 'initializeSheets': result = initializeSheets(...parameters); break;
      case 'getNextContentId': result = getNextContentId(...parameters); break;
      default: throw new Error(`Function ${functionName} not found`);
    }
    
    // Return JSON response with CORS headers
    return ContentService
      .createTextOutput(JSON.stringify(result || {success: false, message: 'No result'}))
      .setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    console.error('doPost Error:', error);
    return ContentService
      .createTextOutput(JSON.stringify({
        success: false,
        message: error.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ============= DATA RETRIEVAL =============
/**
 * Mendapatkan data dari spreadsheet
 * @param {string} sheetName - Nama sheet (default: 'Data')
 * @return {object} - Data dalam format JSON
 */
function getData(sheetName) {
  try {
    // Validasi parameter
    sheetName = sheetName || CONFIG.SHEETS.DATA;
    
    // Ambil spreadsheet via helper
    const ss = getSS();
    let sheet = ss.getSheetByName(sheetName);
    
    // Fallback logic for Master Plan naming
    if (!sheet && sheetName === CONFIG.SHEETS.MASTER) {
      sheet = ss.getSheetByName(CONFIG.SHEETS.MASTER_ALT);
    }
    
    if (!sheet) {
      const allSheets = ss.getSheets().map(s => s.getName()).join(', ');
      throw new Error(`Sheet "${sheetName}" tidak ditemukan. Sheet yang tersedia: ${allSheets}`);
    }
    
    // Ambil semua data
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) { // Hanya header atau kosong
      return {
        success: true,
        message: 'Sheet ditemukan tapi tidak ada data (hanya header atau kosong)',
        data: [],
        headers: data[0] || []
      };
    }
    
    // Konversi ke format JSON dengan normalisasi header
    const rawHeaders = data[0];
    const headers = rawHeaders.map(h => (h || '').toString().trim());
    
    const rows = data.slice(1).map((row, rowIndex) => {
      const obj = {
        id: rowIndex + 1, // Auto increment ID internal
        _rowIndex: rowIndex
      };
      
      headers.forEach((header, index) => {
        if (!header) return;
        
        let value = row[index];
        
        // Proteksi Timezone untuk Tanggal
        if (value instanceof Date) {
          // Format ke YYYY-MM-DD string agar konsisten di frontend
          value = Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
        
        obj[header] = value || '';
        
        // Normalisasi untuk frontend
        const lowerHeader = header.toLowerCase();
        if (lowerHeader === 'judul konten') obj['Judul'] = value || '';
        if (lowerHeader === 'pj' || lowerHeader === 'pic') obj['Editor'] = value || '';
        if (lowerHeader === 'link drive' || lowerHeader === 'link') obj['Link_Drive'] = value || '';
      });
      return obj;
    });
    
    // Sort descending by ID (asumsi ID adalah string/number unik)
    rows.sort((a, b) => {
      if (a.ID && b.ID) {
        return b.ID.toString().localeCompare(a.ID.toString(), undefined, {numeric: true, sensitivity: 'base'});
      }
      return b.id - a.id;
    });
    
    Logger.log('getData success - Sheet: ' + sheetName + ', Rows: ' + rows.length);
    
    return {
      success: true,
      data: rows,
      count: rows.length,
      headers: headers
    };
    
  } catch (error) {
    Logger.log('Error getData: ' + error.toString());
    return {
      success: false,
      message: error.toString(),
      data: []
    };
  }
}

// ============= DATA CREATION =============
/**
 * Menyimpan data baru ke spreadsheet
 * @param {string} sheetName - Nama sheet
 * @param {object} rowData - Data yang akan disimpan
 * @return {object} - Status result
 */
function saveData(sheetName, rowData) {
  try {
    // Validasi input
    if (!rowData || typeof rowData !== 'object') {
      throw new Error('Data invalid: harus berupa object');
    }

    // Validasi field wajib
    if (!rowData.title || rowData.title.trim() === '') {
      throw new Error('Judul tidak boleh kosong');
    }

    // Setup sheet
    sheetName = sheetName || CONFIG.SHEETS.DATA;
    const ss = getSS();
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error('Sheet tidak ditemukan: ' + sheetName);
    }
    
    // Tambahkan timestamp
    rowData.timestamp = new Date().toISOString();
    
    // Ambil header
    const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // Konversi object ke array sesuai urutan header
    const row = headerRow.map(header => {
      if (header === 'id') return '';
      return rowData[header] || '';
    });
    
    // Append row baru
    sheet.appendRow(row);
    
    Logger.log('saveData success - Sheet: ' + sheetName + ', Data: ' + JSON.stringify(rowData));
    
    return {
      success: true,
      message: 'Data berhasil disimpan'
    };
    
  } catch (error) {
    Logger.log('Error saveData: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}

// ============= DATA UPDATE =============
/**
 * Update data di spreadsheet
 * @param {string} sheetName - Nama sheet
 * @param {number} rowIndex - Index row (0-based)
 * @param {object} rowData - Data yang akan diupdate
 * @return {object} - Status result
 */
function updateData(sheetName, rowIndex, rowData) {
  try {
    // Validasi input
    if (rowIndex === null || rowIndex === undefined || rowIndex < 0) {
      throw new Error('Row index tidak valid');
    }

    if (!rowData || typeof rowData !== 'object') {
      throw new Error('Data invalid: harus berupa object');
    }

    // Setup sheet
    sheetName = sheetName || CONFIG.SHEETS.DATA;
    const ss = getSS();
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error('Sheet tidak ditemukan: ' + sheetName);
    }

    // Hitung target row (header di row 1, data mulai dari row 2)
    const targetRow = parseInt(rowIndex) + 2;
    
    if (targetRow > sheet.getLastRow()) {
      throw new Error('Row tidak ditemukan di sheet');
    }
    
    // Update timestamp
    rowData.lastModified = new Date().toISOString();
    
    // Ambil header
    const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // Konversi object ke array sesuai urutan header
    const row = headerRow.map(header => {
      if (header === 'id') return '';
      return rowData[header] || '';
    });
    
    // Update range
    sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
    
    Logger.log('updateData success - Sheet: ' + sheetName + ', Row: ' + targetRow + ', Data: ' + JSON.stringify(rowData));
    
    return {
      success: true,
      message: 'Data berhasil diupdate'
    };
    
  } catch (error) {
    Logger.log('Error updateData: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}

// ============= DATA DELETION =============
/**
 * Hapus data dari spreadsheet
 * @param {string} sheetName - Nama sheet
 * @param {number} rowIndex - Index row (0-based)
 * @return {object} - Status result
 */
function deleteData(sheetName, rowIndex) {
  try {
    // Validasi input
    if (rowIndex === null || rowIndex === undefined || rowIndex < 0) {
      throw new Error('Row index tidak valid');
    }

    // Setup sheet
    sheetName = sheetName || CONFIG.SHEETS.DATA;
    const ss = getSS();
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error('Sheet tidak ditemukan: ' + sheetName);
    }

    // Hitung target row
    const targetRow = parseInt(rowIndex) + 2;
    
    if (targetRow > sheet.getLastRow()) {
      throw new Error('Row tidak ditemukan di sheet');
    }
    
    // Delete row
    sheet.deleteRow(targetRow);
    
    Logger.log('deleteData success - Sheet: ' + sheetName + ', Row: ' + targetRow);
    
    return {
      success: true,
      message: 'Data berhasil dihapus'
    };
    
  } catch (error) {
    Logger.log('Error deleteData: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}

// ============= SEARCH =============
/**
 * Pencarian data dengan filter
 * @param {string} sheetName - Nama sheet
 * @param {string} searchTerm - Term yang dicari
 * @param {string} searchColumn - Kolom yang dicari (opsional)
 * @return {object} - Data hasil pencarian
 */
function searchData(sheetName, searchTerm, searchColumn) {
  try {
    const result = getData(sheetName);
    
    if (!result.success) {
      return result;
    }
    
    const filteredData = result.data.filter(row => {
      const searchLower = String(searchTerm).toLowerCase();
      
      if (searchColumn) {
        // Search di kolom spesifik
        return String(row[searchColumn] || '').toLowerCase().includes(searchLower);
      } else {
        // Search di semua kolom
        return Object.values(row).some(value =>
          String(value || '').toLowerCase().includes(searchLower)
        );
      }
    });
    
    Logger.log('searchData success - Found: ' + filteredData.length + ' results');
    
    return {
      success: true,
      data: filteredData,
      count: filteredData.length
    };
    
  } catch (error) {
    Logger.log('Error searchData: ' + error.toString());
    return {
      success: false,
      message: error.toString(),
      data: []
    };
  }
}

// ============= STATISTICS =============
/**
 * Mendapatkan statistik dashboard
 * @return {object} - Dashboard statistics
 */
function getDashboardStats() {
  try {
    const ss = getSS();
    const dataSheet = ss.getSheetByName(CONFIG.SHEETS.DATA);
    
    if (!dataSheet) {
      throw new Error('Sheet Data tidak ditemukan');
    }
    
    const data = dataSheet.getDataRange().getValues();
    const rowCount = Math.max(0, data.length - 1); // Exclude header
    
    const stats = {
      totalRecords: rowCount,
      lastUpdate: new Date().toISOString(),
      activeUsers: 0,
      pendingTasks: 0
    };
    
    Logger.log('getDashboardStats success - Total Records: ' + rowCount);
    
    return {
      success: true,
      data: stats
    };
    
  } catch (error) {
    Logger.log('Error getDashboardStats: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}

// ============= EXPORT =============
/**
 * Export data ke CSV
 * @param {string} sheetName - Nama sheet
 * @return {object} - CSV data
 */
function exportToCSV(sheetName) {
  try {
    sheetName = sheetName || CONFIG.SHEETS.DATA;
    const ss = getSS();
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error('Sheet tidak ditemukan: ' + sheetName);
    }
    
    const data = sheet.getDataRange().getValues();
    const csv = data.map(row => {
      return row.map(cell => {
        // Escape comma dan quote dalam CSV
        const cellStr = String(cell || '');
        if (cellStr.includes(',') || cellStr.includes('"') || cellStr.includes('\n')) {
          return '"' + cellStr.replace(/"/g, '""') + '"';
        }
        return cellStr;
      }).join(',');
    }).join('\n');
    
    const filename = sheetName + '_' + new Date().getTime() + '.csv';
    
    Logger.log('exportToCSV success - File: ' + filename);
    
    return {
      success: true,
      data: csv,
      filename: filename
    };
    
  } catch (error) {
    Logger.log('Error exportToCSV: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}

// ============= USER INFO =============
/**
 * Mendapatkan informasi user yang login
 * @return {object} - User info
 */
function getUserInfo() {
  try {
    const user = Session.getActiveUser();
    const email = user.getEmail();
    
    const info = {
      success: true,
      data: {
        email: email,
        name: email.split('@')[0],
        role: 'Admin'
      }
    };
    
    Logger.log('getUserInfo success - User: ' + email);
    return info;
    
  } catch (error) {
    Logger.log('Error getUserInfo: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}

// ============= UTILITY =============
/**
 * Set Spreadsheet ID (Helper function)
 * @param {string} id - Spreadsheet ID
 */
function setSpreadsheetId(id) {
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', id);
  Logger.log('Spreadsheet ID set to: ' + id);
}



/**
 * Initialize sheets jika belum ada
 */
function initializeSheets() {
  try {
    const ss = getSS();
    
    const requiredSheets = [CONFIG.SHEETS.DATA, CONFIG.SHEETS.USERS, CONFIG.SHEETS.SETTINGS, CONFIG.SHEETS.MASTER];
    
    requiredSheets.forEach(sheetName => {
      if (!ss.getSheetByName(sheetName)) {
        const sheet = ss.insertSheet(sheetName);
        
        // Add headers untuk Data sheet
        if (sheetName === CONFIG.SHEETS.DATA) {
          const headers = ['id', 'title', 'headline', 'mediaFormat', 'responsible', 'platforms', 'state', 'targetDate', 'timestamp', 'lastModified'];
          sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        }

        // Add headers untuk Master Plan sheet
        if (sheetName === CONFIG.SHEETS.MASTER) {
          const headers = ['ID', 'Judul', 'Format_Konten', 'Platforms', 'Colab', 'Editor', 'Skrip', 'Caption', 'Status', 'Tanggal_Rencana', 'Distribution_Meta', 'Link_Drive'];
          sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
          // Add initial demo data
          const demo = ['Konten-00001', 'Silent Call', 'EDUKASI', 'Tiktok Official, Instagram', '', 'Sudana', '', '', 'PUBLISHED', '2025-12-26', '{"Tiktok Official":{"link":"","date":"2025-12-26","type":"Regular"},"Instagram":{"link":"","date":"2025-12-26","type":"Regular"},"contentType":"Regular"}', 'https://drive.google.com/file/d/1YHEDOoBgIpegGUloTKElZHx4JvsAAodI/view'];
          sheet.appendRow(demo);
        }
        
        // Add headers untuk Settings sheet
        if (sheetName === CONFIG.SHEETS.SETTINGS) {
          const headers = ['Format_Konten', 'Platforms', 'Colab', 'Editor', 'Status', 'Tipe_Konten', 'Kategori_Promo'];
          sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
          // Add initial data as requested
          sheet.getRange(2, 1, 1, headers.length).setValues([['CAROUSELL', 'Facebook', '@arthadashing_', 'Abi', 'NOT STARTED', 'Regular', 'PROGRAM TOKO']]);
        }
        
        Logger.log('Sheet created: ' + sheetName);
      }
    });
    
    return {
      success: true,
      message: 'Sheets initialized successfully'
    };
    
  } catch (error) {
    Logger.log('Error initializeSheets: ' + error.toString());
    return {
      success: false,
      message: error.toString()
    };
  }
}
/**
 * Get categorized settings from Settings sheet
 */
function getSettings() {
  try {
    const ss = getSS();
    let sheet = ss.getSheetByName(CONFIG.SHEETS.SETTINGS);
    
    // Auto-initialize if missing
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.SHEETS.SETTINGS);
      const headers = ['Format_Konten', 'Platforms', 'Colab', 'Editor', 'Status', 'Tipe_Konten', 'Kategori_Promo'];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(2, 1, 1, headers.length).setValues([['CAROUSELL', 'Facebook', '@arthadashing_', 'Abi', 'NOT STARTED', 'Regular', 'PROGRAM TOKO']]);
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const settings = {};

    headers.forEach((header, index) => {
      settings[header] = data.slice(1)
        .map(row => row[index])
        .filter(val => val !== '' && val !== null && val !== undefined);
    });

    return {
      success: true,
      data: settings
    };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Update settings list for a specific category
 */
function updateSettings(category, items) {
  try {
    const ss = getSS();
    let sheet = ss.getSheetByName(CONFIG.SHEETS.SETTINGS);
    
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.SHEETS.SETTINGS);
      const headers = ['Format_Konten', 'Platforms', 'Colab', 'Editor', 'Status', 'Tipe_Konten', 'Kategori_Promo'];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const columnIndex = headers.indexOf(category);
    
    if (columnIndex === -1) throw new Error('Category not found: ' + category);

    // Clear the column (except header)
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, columnIndex + 1, lastRow - 1, 1).clearContent();
    }

    // Write new items
    if (items.length > 0) {
      const values = items.map(item => [item]);
      sheet.getRange(2, columnIndex + 1, values.length, 1).setValues(values);
    }

    return { success: true, message: 'Settings updated' };
  } catch (error) {
    console.error('saveMasterPlan Error:', error);
    return { success: false, message: error.toString() };
  } finally {
    if (lock) lock.releaseLock();
  }
}

function getNextContentId() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // Tunggu sampai 10 detik
    const ss = getSS();
    const sheet = ss.getSheetByName(CONFIG.SHEETS.MASTER);
    if (!sheet) return 'Konten-00001';
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return 'Konten-00001';
    
    const lastId = sheet.getRange(lastRow, 1).getValue().toString();
    const num = (parseInt(lastId.split('-')[1]) || 0) + 1;
    return 'Konten-' + num.toString().padStart(5, '0');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Save or Update Master Plan with Lock
 */
function saveMasterPlan(item) {
  const lock = LockService.getScriptLock();
  try {
    // 1. Tunggu giliran (Race Condition protection)
    if (!lock.tryLock(10000)) {
      return { success: false, message: 'Server sibuk (Lock timeout), silakan coba lagi.' };
    }

    const ss = getSS();
    let sheet = ss.getSheetByName(CONFIG.SHEETS.MASTER);
    if (!sheet) sheet = ss.getSheetByName(CONFIG.SHEETS.MASTER_ALT);
    
    if (!sheet) throw new Error('Sheet Master Plan tidak ditemukan');
    
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // 2. Generate ID jika baru (Berada di dalam Lock)
    if (!item.ID) {
      item.ID = getNextContentIdInternal(sheet);
    }

    // 3. Cari Baris (Update vs Create)
    let rowIndex = -1;
    if (item.ID) {
      const ids = sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), 1).getValues().flat();
      rowIndex = ids.indexOf(item.ID);
    }

    // 4. Mapping Data ke Row
    const rowData = headers.map(h => {
      let val = item[h] || '';
      // Normalisasi tanggal jika string
      if (h.toLowerCase().includes('tanggal') && val && typeof val === 'string') {
        // Simpan sebagai string YYYY-MM-DD agar tidak terpengaruh timezone GAS
        return val.substring(0, 10);
      }
      return val;
    });

    if (rowIndex === -1) {
      sheet.appendRow(rowData);
    } else {
      sheet.getRange(rowIndex + 2, 1, 1, headers.length).setValues([rowData]);
    }

    return { success: true, message: 'Data saved successfully', id: item.ID };

  } catch (error) {
    console.error('saveMasterPlan Error:', error);
    return { success: false, message: error.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Internal function (tanpa lock sendiri) untuk dipanggil dari fungsi ber-lock
 */
function getNextContentIdInternal(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 'Konten-00001';
  
  const lastId = sheet.getRange(lastRow, 1).getValue().toString();
  const parts = lastId.split('-');
  const num = (parts.length > 1 ? parseInt(parts[1]) : 0) + 1;
  return 'Konten-' + num.toString().padStart(5, '0');
}

/**
 * Delete Master Plan with Lock
 */
function deleteMasterPlan(id) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = getSS();
    const sheet = ss.getSheetByName(CONFIG.SHEETS.MASTER);
    const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat();
    const rowIndex = ids.indexOf(id);
    
    if (rowIndex !== -1) {
      sheet.deleteRow(rowIndex + 2);
      return { success: true, message: 'Deleted successfully' };
    }
    throw new Error('Item not found');
  } catch (error) {
    return { success: false, message: error.toString() };
  } finally {
    lock.releaseLock();
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
