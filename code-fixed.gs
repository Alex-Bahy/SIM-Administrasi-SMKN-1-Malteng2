// --- KONFIGURASI ---
const SPREADSHEET_ID = '1bz-PL5rTpEZxcZb5liPhHa7TY_OI-2C7u4CHn5jgbRo';
const FOLDER_ID = '1sLJr-wZt_AM6tINwAhqaU_LBB48I6PgE';
const ADMIN_PASSWORD = 'SMKBisaHebat';
const SHEET_NAME = 'Documents';

// --- API HANDLING (DoGet & DoPost) ---

// Menangani permintaan GET (untuk mengambil data)
function doGet(e) {
  const action = e.parameter.action;
  
  if (action === 'getDocuments') {
    return sendJSON(getDocuments());
  }
  
  // Default: Tampilkan pesan status jika dibuka langsung
  return ContentService.createTextOutput("Sistem Backend SMK Aktif. Gunakan Frontend untuk akses.");
}

// Menangani permintaan POST (untuk upload & hapus)
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;

    if (action === 'login') {
      const isValid = data.password === ADMIN_PASSWORD;
      return sendJSON({ success: isValid });
    }
    
    if (action === 'upload') {
      if (data.password !== ADMIN_PASSWORD) return sendJSON({ success: false, error: "Unauthorized" });
      return sendJSON(uploadFile(data.fileData, data.fileName, data.fileType, data.metadata));
    }

    if (action === 'delete') {
      if (data.password !== ADMIN_PASSWORD) return sendJSON({ success: false, error: "Unauthorized" });
      return sendJSON(deleteDocument(data.id, data.fileUrl));
    }

    return sendJSON({ success: false, error: "Invalid Action" });
    
  } catch (error) {
    return sendJSON({ success: false, error: error.toString() });
  }
}

// Helper untuk mengirim respon JSON dengan CORS (Agar bisa diakses dari GitHub)
function sendJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON)
    // Header ini PENTING agar GitHub bisa mengakses script ini
    .setHeader("Access-Control-Allow-Origin", "*"); 
}

// --- FUNGSI LOGIKA (Sama seperti sebelumnya dengan sedikit penyesuaian) ---

function uploadFile(base64Data, fileName, mimeType, metadata) {
  try {
    const folder = DriveApp.getFolderById(FOLDER_ID);
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const fileUrl = file.getUrl();
    
    // Simpan ke Spreadsheet
    const sheet = getSheet();
    const newRow = [
      Utilities.getUuid(),
      metadata.title,
      metadata.description,
      metadata.category,
      metadata.year,
      fileUrl,
      fileName,
      'admin',
      new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' })
    ];
    sheet.appendRow(newRow);

    return { success: true, message: 'Dokumen berhasil diupload' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getDocuments() {
  try {
    const sheet = getSheet();
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    const documents = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0]) {
        documents.push({
          id: data[i][0],
          title: data[i][1],
          description: data[i][2],
          category: data[i][3],
          year: data[i][4],
          fileUrl: data[i][5],
          fileName: data[i][6],
          uploadedBy: data[i][7],
          timestamp: data[i][8]
        });
      }
    }
    return documents.reverse();
  } catch (error) {
    return [];
  }
}

function deleteDocument(id, fileUrl) {
  try {
    const sheet = getSheet();
    const data = sheet.getDataRange().getValues();
    
    // Hapus dari Sheet
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        sheet.deleteRow(i + 1);
        break;
      }
    }

    // Hapus dari Drive
    try {
      const fileId = fileUrl.match(/[-\w]{25,}/); // Regex ambil ID dari URL
      if (fileId) DriveApp.getFileById(fileId[0]).setTrashed(true);
    } catch (e) {
      console.log("File drive mungkin sudah hilang atau tidak ada akses: " + e);
    }

    return { success: true };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// Helper get Sheet (buat baru jika belum ada)
function getSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = ['ID', 'Title', 'Description', 'Category', 'Year', 'FileURL', 'FileName', 'UploadedBy', 'Timestamp'];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, 9).setBackground('#004AAD').setFontColor('#FFFFFF').setFontWeight('bold');
  }
  return sheet;
}