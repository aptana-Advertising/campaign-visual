/**
 * Google Apps Script backend untuk Campaign Generator (Kuponku).
 * Pasang di spreadsheet: Extensions -> Apps Script -> tempel ke Code.gs.
 *
 * Struktur Google Drive otomatis (di folder induk tempat Spreadsheet disimpan):
 * <Folder Root>/
 *   ├── <File Spreadsheet>
 *   ├── key_visual/<Nama Brand>/<Bulan Tahun>/
 *   └── CV/<Nama Brand>/<Campaign Period>/
 */

const CONFIG = {
  // Kosongkan ('') agar otomatis memakai spreadsheet tempat Apps Script ini terpasang.
  // Isi ID spreadsheet hanya jika script dibuat standalone (tidak lewat Extensions -> Apps Script).
  SPREADSHEET_ID: '',
  SHEET_NAME: 'History',
  BRANDLIST_SHEET_NAME: 'Brandlist',
  // Kosongkan ('') agar otomatis memakai folder induk tempat file Spreadsheet berada.
  // Isi ID folder root secara eksplisit jika ingin menentukan folder lain.
  ROOT_FOLDER_ID: '',
  // Fallback nama folder root jika file Spreadsheet masih ditaruh langsung di root My Drive.
  ROOT_FOLDER_NAME: 'campaign_visual',
  // Nama subfolder di dalam folder root.
  KEY_VISUAL_FOLDER_NAME: 'key_visual',
  CV_FOLDER_NAME: 'CV',
};

const HEADERS = [
  'id',
  'timestamp',
  'brand_name',
  'campaign_type',
  'campaign_period',
  'pdf_link',
  'pdf_file_id',
  'campaign_json',
  'created_by',
];

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || 'list';

    if (action === 'list') {
      return jsonResponse({ success: true, list: listCampaigns_() });
    }

    if (action === 'get') {
      const id = params.id || '';
      if (!id) return jsonResponse({ success: false, error: 'Parameter id wajib diisi.' });
      const campaign = getCampaignById_(id);
      if (!campaign) return jsonResponse({ success: false, error: 'Campaign tidak ditemukan.' });
      return jsonResponse({ success: true, campaign: campaign });
    }

    return jsonResponse({ success: false, error: 'Action tidak dikenal: ' + action });
  } catch (err) {
    return jsonResponse({ success: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    if (payload.action === 'addBrand') {
      return jsonResponse(addBrand_(payload.brand));
    }

    if (payload.action === 'uploadKeyVisual') {
      return jsonResponse(uploadKeyVisual_(payload));
    }

    if (payload.action === 'syncBrandFolders') {
      return jsonResponse(createAllBrandFolders());
    }

    if (payload.deleteId) {
      return jsonResponse(deleteCampaign_(payload.deleteId));
    }

    if (payload.campaignData) {
      return jsonResponse(saveCampaign_(payload));
    }

    return jsonResponse({ success: false, error: 'Payload tidak valid.' });
  } catch (err) {
    return jsonResponse({ success: false, error: err.message || String(err) });
  }
}

function getSpreadsheet_() {
  if (CONFIG.SPREADSHEET_ID) {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pasang script dari Extensions -> Apps Script di spreadsheet, atau isi CONFIG.SPREADSHEET_ID.');
  }
  return active;
}

function addBrand_(brand) {
  if (!brand || !brand.name || !brand.mid) {
    return { success: false, error: 'Nama Brand dan MID wajib diisi.' };
  }
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(CONFIG.BRANDLIST_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.BRANDLIST_SHEET_NAME);
    sheet.appendRow(['No', 'Nama PT', 'Nama Brand', 'MID', 'Brand_Display', 'Brand_logo_url', 'Brand_masking']);
    sheet.setFrozenRows(1);
  }
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const rows = sheet.getRange(1, 1, lastRow, 4).getValues();
  let lastFilledRow = 1; // baris 1 adalah header
  for (let i = 1; i < rows.length; i++) {
    const brandVal = String(rows[i][2] || '').trim();
    const midVal = String(rows[i][3] || '').trim();
    if (brandVal || midVal) {
      lastFilledRow = i + 1;
    }
  }
  const targetRow = lastFilledRow + 1;
  const no = targetRow - 1;
  sheet.getRange(targetRow, 1, 1, 7).setValues([[
    no,
    brand.pt || '',
    brand.name || '',
    brand.mid || '',
    brand.display || brand.name || '',
    brand.logoUrl || '',
    brand.masking || brand.display || brand.name || '',
  ]]);
  try {
    ensureBrandFolders_(brand.name);
  } catch (err) {
    // Jangan gagalkan penambahan brand jika pembuatan folder Drive terkendala izin.
  }
  return { success: true, no: no, row: targetRow };
}

function getHistorySheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    sheet.getRange(1, 9).setValue('created_by');
  }
  return sheet;
}

function getRootFolder_() {
  if (CONFIG.ROOT_FOLDER_ID) {
    return DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
  }
  const myDriveRootId = DriveApp.getRootFolder().getId();
  try {
    const ss = getSpreadsheet_();
    const ssFile = DriveApp.getFileById(ss.getId());
    const parents = ssFile.getParents();
    if (parents.hasNext()) {
      const parent = parents.next();
      if (parent.getId() !== myDriveRootId) {
        return parent;
      }
    }
  } catch (err) {
    // Fallback ke folder ROOT_FOLDER_NAME di My Drive jika parent tidak bisa diakses.
  }
  return getOrCreateSubfolder_(DriveApp.getRootFolder(), CONFIG.ROOT_FOLDER_NAME);
}

function getKeyVisualRootFolder_() {
  return getOrCreateSubfolder_(getRootFolder_(), CONFIG.KEY_VISUAL_FOLDER_NAME);
}

function getCvRootFolder_() {
  return getOrCreateSubfolder_(getRootFolder_(), CONFIG.CV_FOLDER_NAME);
}

function ensureBrandFolders_(brandName) {
  const cleanBrand = sanitizeFolderName_(brandName);
  if (!cleanBrand) return null;
  const kvFolder = getOrCreateSubfolder_(getKeyVisualRootFolder_(), cleanBrand);
  const cvFolder = getOrCreateSubfolder_(getCvRootFolder_(), cleanBrand);
  return { kvFolder: kvFolder, cvFolder: cvFolder };
}

function formatCampaignPeriodFolder_(rawPeriod) {
  let text = String(rawPeriod || '').trim();
  if (!text || text === '-') return 'Tanpa Periode';
  // Rapikan tanggal format DD/MM/YYYY agar menjadi DD-MM-YYYY di nama folder.
  text = text.replace(/(\d{1,2})\/(\d{1,2})\/(\d{4})/g, '$1-$2-$3');
  return sanitizeFolderName_(text) || 'Tanpa Periode';
}

function sanitizeFolderName_(name) {
  return String(name || '')
    .trim()
    .replace(/[\\/:*?"<>|]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function getOrCreateSubfolder_(parent, rawName) {
  const target = sanitizeFolderName_(rawName);
  if (!target) throw new Error('Nama folder kosong.');
  const targetLower = target.toLowerCase();
  const iter = parent.getFolders();
  while (iter.hasNext()) {
    const folder = iter.next();
    if (String(folder.getName() || '').trim().toLowerCase() === targetLower) {
      return folder;
    }
  }
  return parent.createFolder(target);
}

function listFolderNamesMap_(parent) {
  const map = {};
  const iter = parent.getFolders();
  while (iter.hasNext()) {
    const f = iter.next();
    map[String(f.getName() || '').trim().toLowerCase()] = true;
  }
  return map;
}

function uploadKeyVisual_(payload) {
  const brandName = sanitizeFolderName_(payload.brandName);
  const periodMonth = sanitizeFolderName_(payload.periodMonth);
  const filename = sanitizeFolderName_(payload.filename) || 'key_visual.jpg';
  const mimeType = String(payload.mimeType || 'image/jpeg').trim().toLowerCase();
  const rawBase64 = String(payload.fileBase64 || payload.dataUrl || '').trim();

  if (!brandName) {
    return { success: false, error: 'Nama Brand wajib diisi.' };
  }
  if (!periodMonth) {
    return { success: false, error: 'Bulan periode campaign wajib diisi.' };
  }
  if (!rawBase64) {
    return { success: false, error: 'Data gambar kosong.' };
  }
  if (!mimeType.startsWith('image/')) {
    return { success: false, error: 'File yang diunggah harus berupa gambar.' };
  }

  const cleanBase64 = rawBase64.replace(/^data:image\/[^;]+;base64,/i, '').trim();
  const kvRootFolder = getKeyVisualRootFolder_();
  const brandFolder = getOrCreateSubfolder_(kvRootFolder, brandName);
  const monthFolder = getOrCreateSubfolder_(brandFolder, periodMonth);
  const folderPath = CONFIG.KEY_VISUAL_FOLDER_NAME + '/' + brandName + '/' + periodMonth;

  // Jika sourceUrl sudah berupa file Drive di dalam subfolder bulan yang sama, jangan duplikasi.
  const sourceDriveFileId = String(payload.sourceDriveFileId || '').trim();
  if (sourceDriveFileId) {
    try {
      const existingFile = DriveApp.getFileById(sourceDriveFileId);
      const parents = existingFile.getParents();
      while (parents.hasNext()) {
        if (parents.next().getId() === monthFolder.getId()) {
          return {
            success: true,
            reused: true,
            fileId: sourceDriveFileId,
            url: 'https://drive.google.com/file/d/' + sourceDriveFileId + '/view',
            directUrl: 'https://drive.google.com/thumbnail?id=' + sourceDriveFileId + '&sz=w1600',
            folderPath: folderPath,
          };
        }
      }
    } catch (err) {
      // Lanjutkan salin file jika file sumber tidak bisa dicek parent-nya.
    }
  }

  const bytes = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(bytes, mimeType, filename);
  const file = monthFolder.createFile(blob);

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // Abaikan jika kebijakan domain membatasi sharing publik.
  }

  const fileId = file.getId();
  return {
    success: true,
    fileId: fileId,
    url: 'https://drive.google.com/file/d/' + fileId + '/view',
    directUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1600',
    folderPath: folderPath,
  };
}

/**
 * Jalankan fungsi ini sekali dari editor Apps Script (pilih "createAllBrandFolders" -> Run)
 * untuk membuat folder key_visual & CV serta subfolder semua brand dari sheet Brandlist
 * di dalam folder root yang sama dengan Spreadsheet.
 * Folder brand yang sudah ada otomatis dilewati (case-insensitive).
 */
function createAllBrandFolders() {
  const ss = getSpreadsheet_();
  const rootFolder = getRootFolder_();
  const kvRoot = getOrCreateSubfolder_(rootFolder, CONFIG.KEY_VISUAL_FOLDER_NAME);
  const cvRoot = getOrCreateSubfolder_(rootFolder, CONFIG.CV_FOLDER_NAME);

  const sheet = ss.getSheetByName(CONFIG.BRANDLIST_SHEET_NAME);
  if (!sheet) {
    const res = {
      success: false,
      rootFolder: rootFolder.getName(),
      error: 'Sheet "' + CONFIG.BRANDLIST_SHEET_NAME + '" tidak ditemukan.',
    };
    Logger.log(JSON.stringify(res));
    return res;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    const res = {
      success: true,
      rootFolder: rootFolder.getName(),
      keyVisual: { created: 0, skipped: 0 },
      cv: { created: 0, skipped: 0 },
      createdBrands: [],
    };
    Logger.log(JSON.stringify(res, null, 2));
    return res;
  }

  // Cari kolom "Nama Brand" di header baris 1 (fallback kolom C / index 2).
  const lastCol = Math.max(sheet.getLastColumn(), 3);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let brandColIdx = 2;
  for (let c = 0; c < headers.length; c++) {
    if (String(headers[c] || '').trim().toLowerCase() === 'nama brand') {
      brandColIdx = c;
      break;
    }
  }

  const brandValues = sheet.getRange(2, brandColIdx + 1, lastRow - 1, 1).getValues();
  const existingKv = listFolderNamesMap_(kvRoot);
  const existingCv = listFolderNamesMap_(cvRoot);

  const seen = {};
  const createdBrands = [];
  let kvCreated = 0;
  let kvSkipped = 0;
  let cvCreated = 0;
  let cvSkipped = 0;

  for (let i = 0; i < brandValues.length; i++) {
    const name = sanitizeFolderName_(brandValues[i][0]);
    if (!name) continue;
    const key = name.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;

    let addedHere = false;
    if (existingKv[key]) {
      kvSkipped++;
    } else {
      kvRoot.createFolder(name);
      existingKv[key] = true;
      kvCreated++;
      addedHere = true;
    }

    if (existingCv[key]) {
      cvSkipped++;
    } else {
      cvRoot.createFolder(name);
      existingCv[key] = true;
      cvCreated++;
      addedHere = true;
    }

    if (addedHere) createdBrands.push(name);
  }

  const summary = {
    success: true,
    rootFolder: rootFolder.getName(),
    keyVisual: { created: kvCreated, skipped: kvSkipped },
    cv: { created: cvCreated, skipped: cvSkipped },
    createdBrands: createdBrands,
  };
  Logger.log(JSON.stringify(summary, null, 2));
  return summary;
}

function savePdfToDrive_(pdfBase64, pdfFilename, campaignData) {
  if (!pdfBase64) return { pdfLink: '', fileId: '', folderPath: '' };

  const cleanBase64 = String(pdfBase64).replace(/^data:application\/pdf;base64,/, '');
  const bytes = Utilities.base64Decode(cleanBase64);
  const brandName = sanitizeFolderName_(campaignData && campaignData.brand_name) || 'Tanpa Brand';
  const periodFolderName = formatCampaignPeriodFolder_(campaignData && campaignData.campaign_period);
  const fallbackName =
    brandName +
    ' - ' +
    ((campaignData && campaignData.campaign_type) || 'brief') +
    '.pdf';
  const filename = pdfFilename || fallbackName;

  const cvRoot = getCvRootFolder_();
  const brandFolder = getOrCreateSubfolder_(cvRoot, brandName);
  const periodFolder = getOrCreateSubfolder_(brandFolder, periodFolderName);
  const folderPath = CONFIG.CV_FOLDER_NAME + '/' + brandName + '/' + periodFolderName;

  const blob = Utilities.newBlob(bytes, 'application/pdf', filename);
  const file = periodFolder.createFile(blob);

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // Abaikan jika kebijakan domain membatasi sharing publik.
  }

  return {
    pdfLink: file.getUrl(),
    fileId: file.getId(),
    folderPath: folderPath,
  };
}

function listCampaigns_() {
  const sheet = getHistorySheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const colCount = Math.min(Math.max(sheet.getLastColumn(), 8), HEADERS.length);
  const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0]) continue;
    let createdBy = String(row[8] || '');
    let createdByName = '';
    if ((!createdBy || !createdByName) && row[7]) {
      try {
        const parsed = JSON.parse(String(row[7]));
        if (!createdBy && parsed.created_by) createdBy = String(parsed.created_by);
        if (parsed.created_by_name) createdByName = String(parsed.created_by_name);
      } catch (e) { /* abaikan */ }
    }
    list.push({
      id: String(row[0]),
      timestamp: row[1] instanceof Date ? row[1].toISOString() : String(row[1] || ''),
      brand_name: String(row[2] || ''),
      campaign_type: String(row[3] || ''),
      campaign_period: String(row[4] || ''),
      pdf_link: String(row[5] || ''),
      created_by: createdBy,
      created_by_name: createdByName,
    });
  }

  list.reverse();
  return list;
}

function getCampaignById_(id) {
  const sheet = getHistorySheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const rawJson = values[i][7];
      return rawJson ? JSON.parse(String(rawJson)) : null;
    }
  }
  return null;
}

function saveCampaign_(payload) {
  const sheet = getHistorySheet_();
  const campaignData = payload.campaignData || {};
  const updateId = payload.updateId || null;
  const nowIso = new Date().toISOString();

  const uploaded = savePdfToDrive_(payload.pdfBase64, payload.pdfFilename, campaignData);
  const campaignJson = JSON.stringify(campaignData);

  if (updateId) {
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      for (let i = 0; i < values.length; i++) {
        if (String(values[i][0]) === String(updateId)) {
          const existingPdfLink = String(values[i][5] || '');
          const existingFileId = String(values[i][6] || '');
          const existingCreatedBy = String(values[i][8] || '');

          if (uploaded.fileId && existingFileId) {
            try {
              DriveApp.getFileById(existingFileId).setTrashed(true);
            } catch (err) { /* abaikan jika file sudah dihapus */ }
          }

          const finalPdfLink = uploaded.pdfLink || existingPdfLink;
          const finalFileId = uploaded.fileId || existingFileId;
          const finalCreatedBy = campaignData.created_by || existingCreatedBy || '';

          sheet.getRange(i + 2, 1, 1, HEADERS.length).setValues([[
            String(updateId),
            nowIso,
            campaignData.brand_name || '',
            campaignData.campaign_type || '',
            campaignData.campaign_period || '',
            finalPdfLink,
            finalFileId,
            campaignJson,
            finalCreatedBy,
          ]]);

          return {
            success: true,
            id: String(updateId),
            pdfLink: finalPdfLink,
          };
        }
      }
    }
  }

  const newId = Utilities.getUuid();
  sheet.appendRow([
    newId,
    nowIso,
    campaignData.brand_name || '',
    campaignData.campaign_type || '',
    campaignData.campaign_period || '',
    uploaded.pdfLink,
    uploaded.fileId,
    campaignJson,
    campaignData.created_by || '',
  ]);

  return {
    success: true,
    id: newId,
    pdfLink: uploaded.pdfLink,
  };
}

function deleteCampaign_(deleteId) {
  const sheet = getHistorySheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: false, error: 'Data riwayat kosong.' };

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(deleteId)) {
      const fileId = String(values[i][6] || '');
      if (fileId) {
        try {
          DriveApp.getFileById(fileId).setTrashed(true);
        } catch (err) { /* abaikan jika file sudah tidak ada */ }
      }
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }

  return { success: false, error: 'Campaign tidak ditemukan.' };
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
