```javascript
/**
 * BACKEND GOOGLE APPS SCRIPT UNTUK KOMDIGI JATIMers WORKPLAN
 * Mendukung:
 * - Sinkronisasi Database (PIC, Tugas, Subtugas, Biaya, File RAB, & Lampiran)
 * - Auto-Upload File Attachment / File RAB ke Google Drive (opsional via action 'upload')
 *
 * Cara Pasang:
 * 1. Buka Google Sheets Anda (melalui browser desktop/laptop).
 * 2. Klik menu Ekstensi (Extensions) > Apps Script.
 * 3. Hapus kode lama, tempel (paste) seluruh kode ini, lalu klik Simpan.
 * 4. Klik Terapkan (Deploy) > Deployment baru (New deployment) > Jenis: Aplikasi Web (Web app).
 *    - Jalankan sebagai (Execute as): Saya (Me)
 *    - Siapa yang memiliki akses (Who has access): Siapa saja (Anyone)
 * 5. Klik Terapkan, izinkan akses, lalu salin URL Web App terbaru.
 */

const SHEET_NAME = 'Database';
const UPLOAD_FOLDER_NAME = 'KOMDIGI_WORKPLAN_FILES';

/**
 * Mengambil sheet 'Database', atau membuatnya secara otomatis jika belum ada.
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange('A1:C1').setValues([['Key', 'Value', 'UpdatedAt']]);
  }
  return sheet;
}

/**
 * Mengambil atau membuat folder Google Drive khusus penyimpanan file attachment & RAB.
 */
function getOrCreateUploadFolder() {
  const folders = DriveApp.getFoldersByName(UPLOAD_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(UPLOAD_FOLDER_NAME);
}

/**
 * Menyimpan file base64 ke Google Drive dan mengembalikan URL file.
 */
function uploadFileToDrive(fileName, mimeType, base64Data) {
  const folder = getOrCreateUploadFolder();
  const decoded = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(decoded, mimeType || 'application/octet-stream', fileName || 'lampiran');
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {
    id: file.getId(),
    name: file.getName(),
    url: file.getUrl()
  };
}

/**
 * Mengambil data dari Google Sheets (HTTP GET)
 */
function doGet(e) {
  const sheet = getOrCreateSheet();
  const data = sheet.getDataRange().getValues();
  let payload = {
    title: 'KOMDIGI JATIMers WORKPLAN',
    pics: [],
    tasks: [],
    deletedTasks: {},
    deletedSubtasks: {},
    notificationLogs: {},
    messages: [],
    presence: {}
  };

  for (let i = 1; i < data.length; i++) {
    const key = data[i][0];
    const val = data[i][1];
    if (key === 'workplan_json' && val) {
      try {
        const parsed = JSON.parse(val);
        if (parsed && typeof parsed === 'object') {
          payload = {
            ...payload,
            ...parsed,
            pics: Array.isArray(parsed.pics) ? parsed.pics : [],
            tasks: Array.isArray(parsed.tasks) ? parsed.tasks : [],
            deletedTasks: (parsed.deletedTasks && typeof parsed.deletedTasks === 'object') ? parsed.deletedTasks : {},
            deletedSubtasks: (parsed.deletedSubtasks && typeof parsed.deletedSubtasks === 'object') ? parsed.deletedSubtasks : {},
            notificationLogs: (parsed.notificationLogs && typeof parsed.notificationLogs === 'object') ? parsed.notificationLogs : {},
            messages: Array.isArray(parsed.messages) ? parsed.messages : [],
            presence: (parsed.presence && typeof parsed.presence === 'object') ? parsed.presence : {}
          };
        }
      } catch (err) {
        // Gunakan nilai default jika gagal parsing JSON
      }
      break;
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', data: payload }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Menyimpan data ke Google Sheets atau upload file ke Google Drive (HTTP POST)
 */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);

    // Jika request adalah upload file ke Google Drive
    if (body && body.action === 'upload' && body.base64Data) {
      const uploaded = uploadFileToDrive(body.fileName, body.mimeType, body.base64Data);
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', file: uploaded }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Default: Simpan seluruh data workplan ke Google Sheets
    const sheet = getOrCreateSheet();
    const now = new Date().toISOString();
    const jsonString = JSON.stringify(body);

    const data = sheet.getDataRange().getValues();
    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'workplan_json') {
        rowIdx = i + 1;
        break;
      }
    }

    if (rowIdx !== -1) {
      sheet.getRange(rowIdx, 2, 1, 2).setValues([[jsonString, now]]);
    } else {
      sheet.appendRow(['workplan_json', jsonString, now]);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', updatedAt: now }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
```
