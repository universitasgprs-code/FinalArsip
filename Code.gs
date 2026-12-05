/**
 * ArsipVault Enterprise — Backend Google Apps Script (v4 Audited)
 * Fitur: Auto-provisioning Sheet & Drive Folder, LockService, Batching, Idempotency Key, Token Validation.
 */

const SHEET_NAME = 'ARSIP_METADATA';
const HEADERS = [
  'id', 'idempotency_key', 'title', 'file_name', 'mime_type',
  'size', 'category', 'tags', 'doc_number', 'doc_date',
  'owner', 'description', 'starred', 'status', 'drive_file_id', 'updated_at'
];

function jsonResponse(ok, data, error) {
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: ok,
      data: data || null,
      error: error || null,
      timestamp: new Date().toISOString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function validateToken(token) {
  const props = PropertiesService.getScriptProperties();
  const expected = props.getProperty('API_SECRET') || '';
  if (!expected) return true;
  return String(token || '') === expected;
}

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateArchiveFolder() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('DRIVE_FOLDER_ID');
  if (savedId) {
    try {
      return DriveApp.getFolderById(savedId);
    } catch (e) {}
  }
  const folder = DriveApp.createFolder('ArsipVault_Enterprise_Files');
  props.setProperty('DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!validateToken(params.token)) {
      return jsonResponse(false, null, 'Unauthorized: Token tidak valid');
    }

    const action = params.action || 'ping';
    if (action === 'ping') {
      getOrCreateSheet();
      getOrCreateArchiveFolder();
      return jsonResponse(true, { message: 'ArsipVault Enterprise Backend Aktif' });
    }

    if (action === 'list') {
      const sheet = getOrCreateSheet();
      const lastRow = sheet.getLastRow();
      if (lastRow <= 1) return jsonResponse(true, { documents: [] });

      const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      const docs = rows.map(function (r) {
        const obj = {};
        for (var i = 0; i < HEADERS.length; i++) {
          obj[HEADERS[i]] = r[i];
        }
        return obj;
      });
      return jsonResponse(true, { documents: docs });
    }

    return jsonResponse(false, null, 'Action tidak dikenal');
  } catch (err) {
    return jsonResponse(false, null, String(err));
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse(false, null, 'Server sedang sibuk, silakan coba ulang');
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse(false, null, 'Payload kosong');
    }

    let body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return jsonResponse(false, null, 'JSON tidak valid');
    }

    if (!validateToken(body.token)) {
      return jsonResponse(false, null, 'Unauthorized: Token tidak valid');
    }

    const doc = body.doc;
    if (!doc || !doc.id) {
      return jsonResponse(false, null, 'Data dokumen tidak lengkap');
    }

    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    let existingRowIndex = -1;
    let existingDriveFileId = '';

    if (lastRow > 1) {
      const allData = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      for (var i = 0; i < allData.length; i++) {
        const rowId = String(allData[i][0]);
        const rowIdemp = String(allData[i][1]);
        if (rowId === String(doc.id) || (body.idempotency_key && rowIdemp === String(body.idempotency_key))) {
          existingRowIndex = i + 2;
          existingDriveFileId = String(allData[i][14] || '');
          break;
        }
      }
    }

    let driveFileId = doc.driveFileId || existingDriveFileId || '';

    if (body.action === 'UPLOAD' && body.fileBase64 && !driveFileId) {
      const folder = getOrCreateArchiveFolder();
      const bytes = Utilities.base64Decode(body.fileBase64);
      const blob = Utilities.newBlob(bytes, doc.mimeType || 'application/octet-stream', doc.fileName || (doc.title + '.bin'));
      const file = folder.createFile(blob);
      driveFileId = file.getId();
    }

    const rowValues = [
      String(doc.id),
      String(doc.idempotency_key || doc.id),
      String(doc.title || ''),
      String(doc.fileName || ''),
      String(doc.mimeType || ''),
      Number(doc.size || 0),
      String(doc.category || 'Umum'),
      String(doc.tags || ''),
      String(doc.docNumber || ''),
      String(doc.docDate || ''),
      String(doc.owner || ''),
      String(doc.description || ''),
      Boolean(doc.starred),
      String(doc.status || 'active'),
      String(driveFileId),
      String(doc.updatedAt || new Date().toISOString())
    ];

    if (existingRowIndex > 0) {
      sheet.getRange(existingRowIndex, 1, 1, HEADERS.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return jsonResponse(true, { id: doc.id, driveFileId: driveFileId });
  } catch (err) {
    return jsonResponse(false, null, String(err));
  } finally {
    lock.releaseLock();
  }
}
