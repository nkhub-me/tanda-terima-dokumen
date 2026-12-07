// ... existing code ...
const APPS_SCRIPT_TEMPLATE = `function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents)
      ? e.postData.contents
      : ((e && e.parameter && e.parameter.payload) ? e.parameter.payload : '{}');
    const data = JSON.parse(raw || '{}');
    const action = data.action || 'sync_sheet';
    const props = PropertiesService.getScriptProperties();

    let ss = null;
    const lockedId = props.getProperty('LOCKED_SPREADSHEET_ID') || props.getProperty('AUTO_SPREADSHEET_ID') || '';
    const requestedId = (data.spreadsheetId && data.spreadsheetId !== 'AUTO_CREATE') ? data.spreadsheetId : '';

    if (lockedId) {
      ss = SpreadsheetApp.openById(lockedId);
    } else if (requestedId) {
      ss = SpreadsheetApp.openById(requestedId);
      props.setProperty('LOCKED_SPREADSHEET_ID', ss.getId());
    } else if (action === 'create_spreadsheet') {
      const title = data.spreadsheetTitle || ((data.mainTitle || 'Tanda Terima Berkas') + ' - ' + (data.subTitle || 'BPR Modern Expres Cabang Luwuk'));
      ss = SpreadsheetApp.create(title);
      props.setProperty('LOCKED_SPREADSHEET_ID', ss.getId());
    } else {
      ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) {
        return jsonOut({ ok: false, error: 'Worksheet belum dibuat. Klik tombol + Buat Spreadsheet Baru terlebih dahulu.' });
      }
      props.setProperty('LOCKED_SPREADSHEET_ID', ss.getId());
    }

    const targetFolder = getTargetDriveFolder(data.folderId, data.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk');
    if (targetFolder) {
      ensureFileInFolder(ss.getId(), targetFolder);
    }

    let ownerEmail = '';
    try {
      ownerEmail = Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '';
    } catch (_) {}

    const sheet = data.sheetName
      ? (ss.getSheetByName(data.sheetName) || ss.insertSheet(data.sheetName))
      : ss.getSheets()[0];

    writeRowsToSheet(sheet, data.mainTitle, data.subTitle, data.rows || []);
    writeSignaturesSheet(ss, sheet.getName(), data.rows || []);

    if (data.saveDriveBackup && targetFolder) {
      const jsonFolder = getOrCreateFolder(targetFolder, 'Backup-JSON');
      const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm-ss');
      jsonFolder.createFile('backup-' + stamp + '.json', JSON.stringify({
        mainTitle: data.mainTitle,
        subTitle: data.subTitle,
        rows: data.rows || []
      }, null, 2), MimeType.PLAIN_TEXT);
    }

    return jsonOut({
      ok: true,
      locked: true,
      ownerEmail: ownerEmail,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      folderId: targetFolder ? targetFolder.getId() : '',
      folderName: targetFolder ? targetFolder.getName() : (data.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk'),
      folderUrl: targetFolder ? targetFolder.getUrl() : ''
    });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function writeRowsToSheet(sheet, mainTitle, subTitle, rows) {
  const COLS = 13;
  const pad13 = function(arr) {
    const out = [];
    for (let c = 0; c < COLS; c++) {
      const v = arr && arr[c] !== undefined && arr[c] !== null ? arr[c] : '';
      out.push(v);
    }
    return out;
  };
  const values = [
    pad13([mainTitle || 'TANDA TERIMA PERMINTAAN DAN PEMERIKSAAN BERKAS']),
    pad13([subTitle || 'BPR MODERN EXPRES CABANG LUWUK']),
    pad13([]),
    pad13(['No', 'JENIS DOKUMEN', 'TGL DIMINTA', 'JML DOKUMEN', 'DITERIMA', '', '', '', 'DIKEMBALIKAN', '', '', '', 'KET']),
    pad13(['', '', '', '', 'TGL', 'JML', 'MENYERAHKAN (NAMA & TTD)', 'MENERIMA (NAMA & TTD)', 'TGL', 'JML', 'MENYERAHKAN (NAMA & TTD)', 'MENERIMA (NAMA & TTD)', ''])
  ];
  const list = Array.isArray(rows) ? rows : [];
  list.forEach(function(r, i) {
    values.push(pad13([
      i + 1,
      r.jenis || '',
      r.tglDiminta || '',
      r.jmlDiminta || '',
      r.tglTerima || '',
      r.jmlTerima || '',
      r.namaTerimaSerah || '',
      r.namaTerimaTerima || '',
      r.tglKembali || '',
      r.jmlKembali || '',
      r.namaKembaliSerah || '',
      r.namaKembaliTerima || '',
      r.ket || ''
    ]));
  });
  while (values.length < 10) {
    values.push(pad13([values.length - 4, '', '', '', '', '', '', '', '', '', '', '', '']));
  }
  sheet.clearContents();
  if (sheet.getMaxRows() < values.length + 10) {
    sheet.insertRowsAfter(sheet.getMaxRows(), values.length + 10 - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < COLS) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), COLS - sheet.getMaxColumns());
  }
  sheet.getRange(1, 1, values.length, COLS).setValues(values);
  sheet.getRange(6, 3, Math.max(1, values.length - 5), 1).setNumberFormat('@');
  sheet.getRange(6, 5, Math.max(1, values.length - 5), 1).setNumberFormat('@');
  sheet.getRange(6, 9, Math.max(1, values.length - 5), 1).setNumberFormat('@');
  formatTableLayout(sheet, values.length);
}

function formatTableLayout(sheet, totalRows) {
  try {
    sheet.getRange('A1:M1').merge().setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sheet.getRange('A2:M2').merge().setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sheet.getRange('A4:A5').merge();
    sheet.getRange('B4:B5').merge();
    sheet.getRange('C4:C5').merge();
    sheet.getRange('D4:D5').merge();
    sheet.getRange('E4:H4').merge().setBackground('#dbeafe');
    sheet.getRange('I4:L4').merge().setBackground('#d1fae5');
    sheet.getRange('M4:M5').merge();

    const headerRange = sheet.getRange(4, 1, 2, 13);
    headerRange.setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sheet.getRange('A4:D5').setBackground('#e2e8f0');
    sheet.getRange('E5:H5').setBackground('#eff6ff');
    sheet.getRange('I5:L5').setBackground('#ecfdf5');
    sheet.getRange('M4:M5').setBackground('#e2e8f0');

    const tableRange = sheet.getRange(4, 1, Math.max(2, totalRows - 3), 13);
    tableRange.setBorder(true, true, true, true, true, true, '#64748b', SpreadsheetApp.BorderStyle.SOLID);
    tableRange.setVerticalAlignment('middle').setWrap(true);
    sheet.getRange(6, 1, Math.max(1, totalRows - 5), 1).setHorizontalAlignment('center');

    const widths = [45, 240, 105, 80, 100, 70, 175, 175, 100, 70, 175, 175, 150];
    widths.forEach(function(w, idx) {
      sheet.setColumnWidth(idx + 1, w);
    });
  } catch (_) {}
}

function writeSignaturesSheet(ss, targetSheetName, rows) {
  const sigSheetName = '_TTD_DATA';
  let sigSheet = ss.getSheetByName(sigSheetName);
  if (!sigSheet) {
    sigSheet = ss.insertSheet(sigSheetName);
    try { sigSheet.hideSheet(); } catch (_) {}
  }
  const existing = sigSheet.getDataRange().getValues();
  const kept = [['SHEET_NAME', 'ROW_INDEX', 'TTD_TERIMA_SERAH', 'TTD_TERIMA_TERIMA', 'TTD_KEMBALI_SERAH', 'TTD_KEMBALI_TERIMA']];
  for (let i = 1; i < existing.length; i++) {
    if (String(existing[i][0] || '') !== String(targetSheetName || '')) {
      kept.push(existing[i]);
    }
  }
  (rows || []).forEach(function(r, idx) {
    if (r.ttdTerimaSerah || r.ttdTerimaTerima || r.ttdKembaliSerah || r.ttdKembaliTerima) {
      kept.push([
        targetSheetName || '',
        idx,
        r.ttdTerimaSerah || '',
        r.ttdTerimaTerima || '',
        r.ttdKembaliSerah || '',
        r.ttdKembaliTerima || ''
      ]);
    }
  });
  sigSheet.clearContents();
  if (sigSheet.getMaxRows() < kept.length + 5) {
    sigSheet.insertRowsAfter(sigSheet.getMaxRows(), kept.length + 5 - sigSheet.getMaxRows());
  }
  sigSheet.getRange(1, 1, kept.length, 6).setValues(kept);
}

function readSignaturesMap(ss, targetSheetName) {
  const map = {};
  const sigSheet = ss.getSheetByName('_TTD_DATA');
  if (!sigSheet) return map;
  const data = sigSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '') === String(targetSheetName || '')) {
      const rowIdx = Number(data[i][1]);
      map[rowIdx] = {
        ttdTerimaSerah: String(data[i][2] || ''),
        ttdTerimaTerima: String(data[i][3] || ''),
        ttdKembaliSerah: String(data[i][4] || ''),
        ttdKembaliTerima: String(data[i][5] || '')
      };
    }
  }
  return map;
}

function formatCellDateYMD(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\\d{4}-\\d{2}-\\d{2}$/.test(s)) return s;
  const dmy = s.match(/^(\\d{1,2})[\\/\\-](\\d{1,2})[\\/\\-](\\d{4})$/);
  if (dmy) {
    return dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2);
  }
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return s;
}

function doGet(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const p = (e && e.parameter) ? e.parameter : {};
    const sheetId = p.sheetId || props.getProperty('LOCKED_SPREADSHEET_ID') || props.getProperty('AUTO_SPREADSHEET_ID') || '';
    let ss = sheetId ? SpreadsheetApp.openById(sheetId) : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return jsonOut({ ok: false, error: 'Worksheet belum dibuat.' });
    }
    const sheet = p.sheetName ? (ss.getSheetByName(p.sheetName) || ss.getSheets()[0]) : ss.getSheets()[0];
    const lastRow = sheet.getLastRow();
    const sigMap = readSignaturesMap(ss, sheet.getName());
    const rows = [];
    if (lastRow >= 6) {
      const vals = sheet.getRange(6, 1, lastRow - 5, 13).getValues();
      vals.forEach(function(r, idx) {
        const sigs = sigMap[idx] || {};
        rows.push({
          jenis: String(r[1] || ''),
          tglDiminta: formatCellDateYMD(r[2]),
          jmlDiminta: String(r[3] || ''),
          tglTerima: formatCellDateYMD(r[4]),
          jmlTerima: String(r[5] || ''),
          namaTerimaSerah: String(r[6] || ''),
          ttdTerimaSerah: sigs.ttdTerimaSerah || '',
          namaTerimaTerima: String(r[7] || ''),
          ttdTerimaTerima: sigs.ttdTerimaTerima || '',
          tglKembali: formatCellDateYMD(r[8]),
          jmlKembali: String(r[9] || ''),
          namaKembaliSerah: String(r[10] || ''),
          ttdKembaliSerah: sigs.ttdKembaliSerah || '',
          namaKembaliTerima: String(r[11] || ''),
          ttdKembaliTerima: sigs.ttdKembaliTerima || '',
          ket: String(r[12] || '')
        });
      });
    }
    return jsonOut({
      ok: true,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rows: rows
    });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function getTargetDriveFolder(folderId, rootFolderName) {
  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (_) {}
  }
  return getOrCreateFolder(null, rootFolderName || 'Tanda Terima Berkas - BPR Luwuk');
}

function ensureFileInFolder(fileId, folder) {
  try {
    const file = DriveApp.getFileById(fileId);
    const parents = file.getParents();
    while (parents.hasNext()) {
      if (parents.next().getId() === folder.getId()) return;
    }
    file.moveTo(folder);
  } catch (_) {}
}

function getOrCreateFolder(parent, name) {
  const iter = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (iter.hasNext()) return iter.next();
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}`;

    let rows = [];
      connectBtn.textContent = email ? `Terhubung (${email})` : 'Akun Google Terhubung';
      connectBtn.className = 'bg-emerald-400 hover:bg-emerald-300 text-slate-950 font-semibold px-2 py-0.5 md:px-2.5 md:py-1 rounded transition';
    } else {
      connectBtn.textContent = 'Hubungkan Akun Google';
      connectBtn.className = 'bg-amber-500 hover:bg-amber-400 text-slate-950 font-semibold px-2 py-0.5 md:px-2.5 md:py-1 rounded transition';
    }
  }
  updateShareableDeviceLinkPreview();
}

function loadGoogleConfig() {
  try {
    const saved = JSON.parse(localStorage.getItem(CONFIG_KEY));
    if (saved && typeof saved === 'object') {
      googleConfig = { ...googleConfig, ...saved };
      if (googleConfig.spreadsheetId && googleConfig.spreadsheetId !== 'AUTO_CREATE') {
        googleConfig.sheetLocked = true;
      }
    }
    const params = new URLSearchParams(window.location.search || '');
    const qWebhook = (params.get('webhook') || '').trim();
    const qSheetId = (params.get('sheetId') || '').trim();
    const qSheetName = (params.get('sheetName') || '').trim();
    let updatedFromUrl = false;
    if (qWebhook && !googleConfig.webhookUrl) {
      googleConfig.webhookUrl = qWebhook;
      updatedFromUrl = true;
    }
    if (qSheetId && !googleConfig.sheetLocked) {
      googleConfig.spreadsheetId = qSheetId;
      googleConfig.sheetLocked = true;
      updatedFromUrl = true;
    }
    if (qSheetName && !googleConfig.sheetName) {
      googleConfig.sheetName = qSheetName;
      updatedFromUrl = true;
    }
    if (updatedFromUrl) {
      localStorage.setItem(CONFIG_KEY, JSON.stringify(googleConfig));
    }
  } catch (err) {
    console.warn('Gagal memuat konfigurasi Google:', err);
  }
  const autoToggle = document.getElementById('toggleAutoSync');
  if (autoToggle) autoToggle.checked = Boolean(googleConfig.autoSync);
  updateSheetHeaderUI();
}
// ... existing code ...
function openGoogleSettings() {
  document.getElementById('cfgWebhookUrl').value = googleConfig.webhookUrl || '';
  document.getElementById('cfgAccessToken').value = googleConfig.accessTokenSecret || '';
  document.getElementById('cfgClientId').value = googleConfig.clientId || '';
  document.getElementById('cfgSpreadsheetId').value = googleConfig.spreadsheetId || '';
  document.getElementById('cfgSheetName').value = googleConfig.sheetName || '';
  document.getElementById('cfgRootFolderName').value = googleConfig.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk';
  document.getElementById('cfgFolderId').value = googleConfig.folderId || '';
  document.getElementById('appsScriptPreview').textContent = APPS_SCRIPT_TEMPLATE;
  updateSheetHeaderUI();
  updateShareableDeviceLinkPreview();

  const modal = document.getElementById('googleSettingsModal');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
}

function closeGoogleSettings() {
  const modal = document.getElementById('googleSettingsModal');
  modal.classList.add('hidden');
  modal.classList.remove('flex');
}

function saveGoogleSettings(andConnect = false) {
  googleConfig.webhookUrl = document.getElementById('cfgWebhookUrl').value.trim();
  googleConfig.accessTokenSecret = document.getElementById('cfgAccessToken').value.trim();
  googleConfig.clientId = document.getElementById('cfgClientId').value.trim();
  if (!googleConfig.sheetLocked) {
    const enteredId = document.getElementById('cfgSpreadsheetId').value.trim();
    if (enteredId && enteredId !== 'AUTO_CREATE') {
      googleConfig.spreadsheetId = enteredId;
      googleConfig.spreadsheetUrl = '';
      googleConfig.sheetLocked = true;
    }
  }
  googleConfig.sheetName = document.getElementById('cfgSheetName').value.trim();
  googleConfig.rootFolderName = document.getElementById('cfgRootFolderName').value.trim() || 'Tanda Terima Berkas - BPR Luwuk';
  googleConfig.folderId = document.getElementById('cfgFolderId').value.trim();

  if (googleConfig.webhookUrl && !/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/i.test(googleConfig.webhookUrl)) {
    showToast('Peringatan: pastikan Web App URL berakhiran /exec dari menu Deploy Web app.', 'warn');
  }

  saveGoogleConfigStorage();
  closeGoogleSettings();
  showToast(googleConfig.sheetLocked ? 'Pengaturan tersimpan & ID Worksheet terkunci.' : 'Pengaturan Google Drive & Sheet tersimpan.');

  if (googleConfig.webhookUrl && googleConfig.sheetLocked && googleConfig.autoSync) {
    syncToGoogleSheets(false);
  } else if (andConnect && googleConfig.clientId && !googleConfig.webhookUrl) {
    connectGoogle();
  } else if (googleConfig.autoSync && googleConfig.sheetLocked) {
    scheduleAutoSync();
  }
}

async function saveAndCreateSpreadsheet() {
  saveGoogleSettings(false);
  await createSpreadsheetInDrive();
}
// ... existing code ...
function buildSheetValues(minDataRows = 0) {
  const title1 = document.getElementById('docMainTitle').value || 'TANDA TERIMA PERMINTAAN DAN PEMERIKSAAN BERKAS';
  const title2 = document.getElementById('docSubTitle').value || 'BPR MODERN EXPRES CABANG LUWUK';
  const values = [
    [title1, '', '', '', '', '', '', '', '', '', '', '', ''],
    [title2, '', '', '', '', '', '', '', '', '', '', '', ''],
    ['', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['No', 'JENIS DOKUMEN', 'TGL DIMINTA', 'JML DOKUMEN', 'DITERIMA', '', '', '', 'DIKEMBALIKAN', '', '', '', 'KET'],
    ['', '', '', '', 'TGL', 'JML', 'MENYERAHKAN (NAMA & TTD)', 'MENERIMA (NAMA & TTD)', 'TGL', 'JML', 'MENYERAHKAN (NAMA & TTD)', 'MENERIMA (NAMA & TTD)', '']
  ];

  rows.forEach((r, idx) => {
    values.push([
      idx + 1,
      r.jenis || '',
      r.tglDiminta || '',
      r.jmlDiminta || '',
      r.tglTerima || '',
      r.jmlTerima || '',
      r.namaTerimaSerah || '',
      r.namaTerimaTerima || '',
      r.tglKembali || '',
      r.jmlKembali || '',
      r.namaKembaliSerah || '',
      r.namaKembaliTerima || '',
      r.ket || ''
    ]);
  });

  while (values.length < 5 + minDataRows) {
    values.push([values.length - 4, '', '', '', '', '', '', '', '', '', '', '', '']);
  }
  return values;
}

async function formatNewSpreadsheetViaApi(spreadsheetId, sheetId, totalRows) {
  const endRow = Math.max(10, totalRows);
  const colWidths = [45, 240, 105, 80, 100, 70, 175, 175, 100, 70, 175, 175, 150];
  const requests = [
    { mergeCells: { range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 13 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: 13 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 0, endColumnIndex: 1 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 1, endColumnIndex: 2 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 2, endColumnIndex: 3 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 3, endColumnIndex: 4 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 4, startColumnIndex: 4, endColumnIndex: 8 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 4, startColumnIndex: 8, endColumnIndex: 12 }, mergeType: 'MERGE_ALL' } },
    { mergeCells: { range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 12, endColumnIndex: 13 }, mergeType: 'MERGE_ALL' } },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 0, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: 13 },
        cell: {
          userEnteredFormat: {
            horizontalAlignment: 'CENTER',
            verticalAlignment: 'MIDDLE',
            textFormat: { bold: true, fontSize: 12 }
          }
        },
        fields: 'userEnteredFormat(horizontalAlignment,verticalAlignment,textFormat)'
      }
    },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 0, endColumnIndex: 13 },
        cell: {
          userEnteredFormat: {
            backgroundColor: { red: 0.886, green: 0.91, blue: 0.941 },
            horizontalAlignment: 'CENTER',
            verticalAlignment: 'MIDDLE',
            wrapStrategy: 'WRAP',
            textFormat: { bold: true, fontSize: 10 }
          }
        },
        fields: 'userEnteredFormat(backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat)'
      }
    },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 4, endColumnIndex: 8 },
        cell: { userEnteredFormat: { backgroundColor: { red: 0.859, green: 0.918, blue: 0.996 } } },
        fields: 'userEnteredFormat.backgroundColor'
      }
    },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 3, endRowIndex: 5, startColumnIndex: 8, endColumnIndex: 12 },
        cell: { userEnteredFormat: { backgroundColor: { red: 0.82, green: 0.98, blue: 0.898 } } },
        fields: 'userEnteredFormat.backgroundColor'
      }
    },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 5, endRowIndex: Math.max(50, endRow + 20), startColumnIndex: 2, endColumnIndex: 3 },
        cell: { userEnteredFormat: { numberFormat: { type: 'TEXT' }, horizontalAlignment: 'CENTER' } },
        fields: 'userEnteredFormat(numberFormat,horizontalAlignment)'
      }
    },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 5, endRowIndex: Math.max(50, endRow + 20), startColumnIndex: 4, endColumnIndex: 5 },
        cell: { userEnteredFormat: { numberFormat: { type: 'TEXT' }, horizontalAlignment: 'CENTER' } },
        fields: 'userEnteredFormat(numberFormat,horizontalAlignment)'
      }
    },
    {
      repeatCell: {
        range: { sheetId, startRowIndex: 5, endRowIndex: Math.max(50, endRow + 20), startColumnIndex: 8, endColumnIndex: 9 },
        cell: { userEnteredFormat: { numberFormat: { type: 'TEXT' }, horizontalAlignment: 'CENTER' } },
        fields: 'userEnteredFormat(numberFormat,horizontalAlignment)'
      }
    },
    {
      updateBorders: {
        range: { sheetId, startRowIndex: 3, endRowIndex: endRow, startColumnIndex: 0, endColumnIndex: 13 },
        top: { style: 'SOLID', width: 1, color: { red: 0.39, green: 0.45, blue: 0.55 } },
        bottom: { style: 'SOLID', width: 1, color: { red: 0.39, green: 0.45, blue: 0.55 } },
        left: { style: 'SOLID', width: 1, color: { red: 0.39, green: 0.45, blue: 0.55 } },
        right: { style: 'SOLID', width: 1, color: { red: 0.39, green: 0.45, blue: 0.55 } },
        innerHorizontal: { style: 'SOLID', width: 1, color: { red: 0.58, green: 0.64, blue: 0.72 } },
        innerVertical: { style: 'SOLID', width: 1, color: { red: 0.58, green: 0.64, blue: 0.72 } }
      }
    }
  ];

  colWidths.forEach((pixelSize, colIdx) => {
    requests.push({
      updateDimensionProperties: {
        range: { sheetId, dimension: 'COLUMNS', startIndex: colIdx, endIndex: colIdx + 1 },
        properties: { pixelSize },
        fields: 'pixelSize'
      }
    });
  });

  await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${oauthToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ requests })
  });
}

async function syncSignaturesViaOAuth(spreadsheetId, targetSheetName) {
  try {
    const metaRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=sheets.properties`, {
      headers: { Authorization: `Bearer ${oauthToken}` }
    });
    if (!metaRes.ok) return;
    const meta = await metaRes.json();
    const sheetsList = Array.isArray(meta.sheets) ? meta.sheets : [];
    const hasSigSheet = sheetsList.some(s => s.properties && s.properties.title === '_TTD_DATA');

    if (!hasSigSheet) {
      await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`, {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${oauthToken}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          requests: [{ addSheet: { properties: { title: '_TTD_DATA', hidden: true } } }]
        })
      });
    }

    const sigValues = [['SHEET_NAME', 'ROW_INDEX', 'TTD_TERIMA_SERAH', 'TTD_TERIMA_TERIMA', 'TTD_KEMBALI_SERAH', 'TTD_KEMBALI_TERIMA']];
    rows.forEach((r, idx) => {
      if (r.ttdTerimaSerah || r.ttdTerimaTerima || r.ttdKembaliSerah || r.ttdKembaliTerima) {
        sigValues.push([
          targetSheetName,
          idx,
          r.ttdTerimaSerah || '',
          r.ttdTerimaTerima || '',
          r.ttdKembaliSerah || '',
          r.ttdKembaliTerima || ''
        ]);
      }
    });

    await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent('_TTD_DATA!A1:F1000')}:clear`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${oauthToken}` }
    });

    await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent('_TTD_DATA!A1')}?valueInputOption=RAW`, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${oauthToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: sigValues })
    });
  } catch (err) {
    console.warn('Gagal menyinkronkan _TTD_DATA via OAuth:', err);
  }
}

async function syncViaOAuth() {
  const spreadsheetId = googleConfig.spreadsheetId || DEFAULT_SPREADSHEET_ID;
  if (!spreadsheetId) {
    throw new Error('Worksheet belum dibuat. Klik tombol + Buat Spreadsheet Baru terlebih dahulu.');
  }

  const sheetName = googleConfig.sheetName || 'Tanda Terima';
  const values = buildSheetValues(5);
  const range = `${sheetName}!A1:M${Math.max(12, values.length + 5)}`;

  await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(range)}:clear`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${oauthToken}` }
  });

  const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(`${sheetName}!A1`)}?valueInputOption=RAW`, {
    method: 'PUT',
    headers: {
      Authorization: `Bearer ${oauthToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ values })
  });

  if (!res.ok) {
    throw new Error(`HTTP ${res.status}`);
  }

  await syncSignaturesViaOAuth(spreadsheetId, sheetName);
}
      }
    }
  ];

  colWidths.forEach((pixelSize, colIdx) => {
    requests.push({
      updateDimensionProperties: {
        range: { sheetId, dimension: 'COLUMNS', startIndex: colIdx, endIndex: colIdx + 1 },
        properties: { pixelSize },
        fields: 'pixelSize'
      }
    });
  });

  await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${oauthToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ requests })
  });
}

async function syncViaOAuth() {
  const spreadsheetId = googleConfig.spreadsheetId || DEFAULT_SPREADSHEET_ID;
  if (!spreadsheetId) {
    throw new Error('Worksheet belum dibuat. Klik tombol + Buat Spreadsheet Baru terlebih dahulu.');
  }

  const sheetName = googleConfig.sheetName || 'Tanda Terima';
  const values = buildSheetValues(5);
  const range = `${sheetName}!A1:M${Math.max(12, values.length + 5)}`;

  await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(range)}:clear`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${oauthToken}` }
  });

  const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(`${sheetName}!A1`)}?valueInputOption=USER_ENTERED`, {
    method: 'PUT',
    headers: {
      Authorization: `Bearer ${oauthToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ values })
  });

  if (!res.ok) {
    throw new Error(`HTTP ${res.status}`);
  }
}
// ... existing code ...
async function flushSyncQueue(isSilent = true) {
  if (isSyncing) {
    hasPendingSync = true;
    return;
  }

  if (!googleConfig.sheetLocked || !googleConfig.spreadsheetId) {
    setSyncStatus('Menunggu Buat Spreadsheet Baru', 'idle');
    return;
  }

  isSyncing = true;
  hasPendingSync = false;

  try {
    if (googleConfig.webhookUrl) {
      setSyncStatus('Menyinkronkan ke Google Sheet...', 'syncing');
      const res = await sendWebhookPayload({ action: 'sync_sheet' });
      if (res && res.ok === false) {
        throw new Error(res.error || 'Gagal sinkron');
      }
      if (!googleConfig.sheetLocked && res && res.spreadsheetId) {
        googleConfig.spreadsheetId = res.spreadsheetId;
        googleConfig.sheetLocked = true;
      }
      if (res && res.spreadsheetUrl && !googleConfig.spreadsheetUrl) {
        googleConfig.spreadsheetUrl = res.spreadsheetUrl;
      }
      if (res && res.ownerEmail) {
        googleConfig.connectedEmail = res.ownerEmail;
      }
      if (res && res.folderId) {
        googleConfig.folderId = res.folderId;
      }
      if (res && res.folderName) {
        googleConfig.rootFolderName = res.folderName;
      }
      if (res && res.folderUrl) {
        googleConfig.folderUrl = res.folderUrl;
      }
      saveGoogleConfigStorage();
      const jam = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      setSyncStatus(`Tersinkron (${jam})`, 'ok');
      if (!isSilent) showToast('Data berhasil disinkronkan ke Google Sheets!');
    } else if (oauthToken) {
      setSyncStatus('Menyinkronkan via Google API...', 'syncing');
      await syncViaOAuth();
      const jam = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      setSyncStatus(`Tersinkron (${jam})`, 'ok');
      if (!isSilent) showToast('Data berhasil disinkronkan ke Google Sheets!');
    } else {
      setSyncStatus('Tersimpan Lokal (Hubungkan Google / Web App untuk Sync)', 'idle');
      if (!isSilent) {
        openGoogleSettings();
        showToast('Hubungkan Akun Google atau isi Apps Script Web App URL dulu.', 'warn');
      }
    }
  } catch (err) {
    console.warn('Error sinkron:', err);
    setSyncStatus('Gagal sinkron, mencoba ulang...', 'error');
    if (!isSilent) showToast(`Sinkronisasi gagal: ${err.message}`, 'error');
    scheduleRetry();
  } finally {
    isSyncing = false;
    if (hasPendingSync) {
      hasPendingSync = false;
      flushSyncQueue(true);
    }
  }
}
// ... existing code ...
      if (data && data.ok === false) throw new Error(data.error || 'Gagal memuat data');
      if (!googleConfig.sheetLocked && data && data.spreadsheetId) {
        googleConfig.spreadsheetId = data.spreadsheetId;
        googleConfig.sheetLocked = true;
      }
      if (data && data.spreadsheetUrl && !googleConfig.spreadsheetUrl) {
        googleConfig.spreadsheetUrl = data.spreadsheetUrl;
      }
      if (data && data.ownerEmail) {
        googleConfig.connectedEmail = data.ownerEmail;
      }
      const remoteRows = Array.isArray(data.rows) ? data.rows : [];
      if (remoteRows.length > 0) {
        let hadLocalOnlySig = false;
        const merged = remoteRows.map((r, idx) => {
          const localMatch = rows[idx] || {};
          const sigs = {
            ttdTerimaSerah: r.ttdTerimaSerah || localMatch.ttdTerimaSerah || '',
            ttdTerimaTerima: r.ttdTerimaTerima || localMatch.ttdTerimaTerima || '',
            ttdKembaliSerah: r.ttdKembaliSerah || localMatch.ttdKembaliSerah || '',
            ttdKembaliTerima: r.ttdKembaliTerima || localMatch.ttdKembaliTerima || ''
          };
          if (
            (!r.ttdTerimaSerah && localMatch.ttdTerimaSerah) ||
            (!r.ttdTerimaTerima && localMatch.ttdTerimaTerima) ||
            (!r.ttdKembaliSerah && localMatch.ttdKembaliSerah) ||
            (!r.ttdKembaliTerima && localMatch.ttdKembaliTerima)
          ) {
            hadLocalOnlySig = true;
          }
          return {
            jenis: String(r.jenis || ''),
            tglDiminta: normalizeDateInput(r.tglDiminta),
            jmlDiminta: String(r.jmlDiminta || ''),
            tglTerima: normalizeDateInput(r.tglTerima),
            jmlTerima: String(r.jmlTerima || ''),
            namaTerimaSerah: String(r.namaTerimaSerah || ''),
            ttdTerimaSerah: sigs.ttdTerimaSerah,
            namaTerimaTerima: String(r.namaTerimaTerima || ''),
            ttdTerimaTerima: sigs.ttdTerimaTerima,
            tglKembali: normalizeDateInput(r.tglKembali),
            jmlKembali: String(r.jmlKembali || ''),
            namaKembaliSerah: String(r.namaKembaliSerah || ''),
            ttdKembaliSerah: sigs.ttdKembaliSerah,
            namaKembaliTerima: String(r.namaKembaliTerima || ''),
            ttdKembaliTerima: sigs.ttdKembaliTerima,
            ket: String(r.ket || '')
          };
        });
        rows = merged;
        saveState(hadLocalOnlySig);
        renderTable();
      }
      setSyncStatus('Tersinkron dengan Google Sheet', 'ok');
      return;
    }

    if (!oauthToken) return;

    const sheetName = googleConfig.sheetName || 'Tanda Terima';
    const spreadsheetId = googleConfig.spreadsheetId || DEFAULT_SPREADSHEET_ID;
    if (!spreadsheetId) return;

    const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(`${sheetName}!A6:M`)}`;
    const res = await fetch(url, { headers: { Authorization: `Bearer ${oauthToken}` } });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    const values = data.values || [];

    const sigMap = {};
    try {
      const sigRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent('_TTD_DATA!A2:F1000')}`, {
        headers: { Authorization: `Bearer ${oauthToken}` }
      });
      if (sigRes.ok) {
        const sigData = await sigRes.json();
        (sigData.values || []).forEach(sr => {
          if (String(sr[0] || '') === String(sheetName)) {
            sigMap[Number(sr[1])] = {
              ttdTerimaSerah: String(sr[2] || ''),
              ttdTerimaTerima: String(sr[3] || ''),
              ttdKembaliSerah: String(sr[4] || ''),
              ttdKembaliTerima: String(sr[5] || '')
            };
          }
        });
      }
    } catch (_) {}

    let hadLocalOnlySig = false;
    const pulled = values
      .filter(r => Array.isArray(r) && r.some(cell => String(cell || '').trim() !== ''))
      .map((r, idx) => {
        const localMatch = rows[idx] || {};
        const remoteSig = sigMap[idx] || {};
        const ttdTerimaSerah = remoteSig.ttdTerimaSerah || localMatch.ttdTerimaSerah || '';
        const ttdTerimaTerima = remoteSig.ttdTerimaTerima || localMatch.ttdTerimaTerima || '';
        const ttdKembaliSerah = remoteSig.ttdKembaliSerah || localMatch.ttdKembaliSerah || '';
        const ttdKembaliTerima = remoteSig.ttdKembaliTerima || localMatch.ttdKembaliTerima || '';
        if (
          (!remoteSig.ttdTerimaSerah && localMatch.ttdTerimaSerah) ||
          (!remoteSig.ttdTerimaTerima && localMatch.ttdTerimaTerima) ||
          (!remoteSig.ttdKembaliSerah && localMatch.ttdKembaliSerah) ||
          (!remoteSig.ttdKembaliTerima && localMatch.ttdKembaliTerima)
        ) {
          hadLocalOnlySig = true;
        }
        return {
          jenis: String(r[1] || ''),
          tglDiminta: normalizeDateInput(r[2]),
          jmlDiminta: String(r[3] || ''),
          tglTerima: normalizeDateInput(r[4]),
          jmlTerima: String(r[5] || ''),
          namaTerimaSerah: String(r[6] || ''),
          ttdTerimaSerah,
          namaTerimaTerima: String(r[7] || ''),
          ttdTerimaTerima,
          tglKembali: normalizeDateInput(r[8]),
          jmlKembali: String(r[9] || ''),
          namaKembaliSerah: String(r[10] || ''),
          ttdKembaliSerah,
          namaKembaliTerima: String(r[11] || ''),
          ttdKembaliTerima,
          ket: String(r[12] || '')
        };
      });

    if (pulled.length > 0) {
      rows = pulled;
      saveState(hadLocalOnlySig);
      renderTable();
    }
    setSyncStatus('Data ditarik dari Google Sheets', 'ok');
  } catch (err) {
    console.warn('Gagal menarik data:', err);
  }
}

function normalizeDateInput(val) {
  if (!val) return '';
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  }
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return '';
}

  const title1 = document.getElementById('docMainTitle').value || 'TANDA TERIMA PERMINTAAN DAN PEMERIKSAAN BERKAS';
  const title2 = document.getElementById('docSubTitle').value || 'BPR MODERN EXPRES CABANG LUWUK';
  const defaultName = `${title1} - ${title2} (${new Date().toISOString().slice(0, 10)})`;

  if (googleConfig.webhookUrl) {
    try {
      setSyncStatus('Membuat & memformat Worksheet baru...', 'syncing');
      const res = await sendWebhookPayload({
        action: 'create_spreadsheet',
        spreadsheetId: '',
        spreadsheetTitle: defaultName,
        mainTitle: title1,
        subTitle: title2,
        rows
      });
      if (res && res.ok === false) {
        throw new Error(res.error || 'Gagal membuat spreadsheet via Web App');
      }
      if (res && res.spreadsheetId) {
        googleConfig.spreadsheetId = res.spreadsheetId;
        googleConfig.spreadsheetUrl = res.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${encodeURIComponent(res.spreadsheetId)}/edit`;
        googleConfig.sheetLocked = true;
        if (res.sheetName) googleConfig.sheetName = res.sheetName;
        if (res.ownerEmail) googleConfig.connectedEmail = res.ownerEmail;
        if (res.folderId) googleConfig.folderId = res.folderId;
        if (res.folderName) googleConfig.rootFolderName = res.folderName;
        if (res.folderUrl) googleConfig.folderUrl = res.folderUrl;
        saveGoogleConfigStorage();
        setSyncStatus('Worksheet dibuat & ID terkunci permanen', 'ok');
        showToast('Worksheet baru berhasil dibuat dengan format tabel & ID otomatis terkunci!');
      } else {
        setSyncStatus('Permintaan buat worksheet terkirim', 'ok');
        showToast('Worksheet diproses. Jika ID belum muncul, klik Buka Worksheet setelah beberapa detik.', 'info');
      }
      return;
    } catch (err) {
      setSyncStatus('Gagal membuat worksheet', 'error');
      showToast(`Gagal via Web App: ${err.message}`, 'error');
      return;
    }
  }

  if (!oauthToken) {
    if (googleConfig.clientId) {
      connectGoogle(() => createSpreadsheetInDrive());
    } else {
      openGoogleSettings();
      showToast('Isi OAuth Client ID lalu hubungkan Akun Google, atau tempel Web App URL lalu klik Simpan & Buat Spreadsheet Baru.', 'warn');
    }
    return;
  }

  try {
    setSyncStatus('Membuat & memformat Worksheet di Google Drive...', 'syncing');
    const targetSheetTitle = googleConfig.sheetName || 'Tanda Terima';
    const createRes = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${oauthToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        properties: { title: defaultName },
        sheets: [{ properties: { title: targetSheetTitle } }]
      })
    });
    if (!createRes.ok) throw new Error(`HTTP ${createRes.status}`);
    const created = await createRes.json();

    const newId = created.spreadsheetId;
    const firstSheetProps = (created.sheets && created.sheets[0] && created.sheets[0].properties) || {};
    const numericSheetId = firstSheetProps.sheetId || 0;

    googleConfig.spreadsheetId = newId;
    googleConfig.spreadsheetUrl = created.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${encodeURIComponent(newId)}/edit`;
    googleConfig.sheetName = firstSheetProps.title || targetSheetTitle;
    googleConfig.sheetLocked = true;
    saveGoogleConfigStorage();

    const initialValues = buildSheetValues(5);
    await syncViaOAuth();
    await formatNewSpreadsheetViaApi(newId, numericSheetId, initialValues.length);

    try {
      const targetFolderId = await ensureOAuthDriveFolderId();
      if (targetFolderId) {
        const metaRes = await fetch(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(newId)}?fields=parents`, {
          headers: { Authorization: `Bearer ${oauthToken}` }
        });
        if (metaRes.ok) {
          const meta = await metaRes.json();
          const prevParents = Array.isArray(meta.parents) ? meta.parents.join(',') : '';
          await fetch(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(newId)}?addParents=${encodeURIComponent(targetFolderId)}${prevParents ? `&removeParents=${encodeURIComponent(prevParents)}` : ''}`, {
            method: 'PATCH',
            headers: { Authorization: `Bearer ${oauthToken}` }
          });
        }
      }
    } catch (_) {}

    setSyncStatus('Worksheet dibuat & ID terkunci permanen', 'ok');
    showToast('Worksheet baru berhasil dibuat lengkap dengan format tabel & ID terkunci permanen!');
  } catch (err) {
    setSyncStatus('Gagal membuat spreadsheet', 'error');
    showToast(`Gagal membuat spreadsheet: ${err.message}`, 'error');
  }
}
// ... existing code ...
