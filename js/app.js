const STORAGE_KEY = 'bpr_luwuk_tanda_terima_v5';
const CONFIG_KEY = 'bpr_luwuk_google_config_v5';
const DEFAULT_SPREADSHEET_ID = '';

const APPS_SCRIPT_TEMPLATE = `function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents)
      ? e.postData.contents
      : ((e && e.parameter && e.parameter.payload) ? e.parameter.payload : '{}');
    const data = JSON.parse(raw || '{}');
    const action = data.action || 'sync_sheet';
    const props = PropertiesService.getScriptProperties();

    const expectedToken = props.getProperty('SCRIPT_TOKEN') || '';
    if (expectedToken && String(data.token || '') !== expectedToken) {
      return jsonOut({ ok: false, error: 'Token akses tidak valid.' });
    }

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

    const savedFolderId = data.folderId || props.getProperty('LOCKED_FOLDER_ID') || '';
    const targetFolder = getTargetDriveFolder(savedFolderId, data.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk');
    if (targetFolder) {
      props.setProperty('LOCKED_FOLDER_ID', targetFolder.getId());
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
    const folderId = props.getProperty('LOCKED_FOLDER_ID') || '';
    let folderUrl = '';
    if (folderId) {
      try { folderUrl = DriveApp.getFolderById(folderId).getUrl(); } catch (_) {}
    }
    return jsonOut({
      ok: true,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      folderId: folderId,
      folderUrl: folderUrl,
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
let activeModalTarget = null;
const pads = {};

let googleConfig = {
  clientId: '',
  webhookUrl: '',
  accessTokenSecret: '',
  spreadsheetId: '',
  spreadsheetUrl: '',
  sheetName: '',
  sheetLocked: false,
  folderId: '',
  folderUrl: '',
  connectedEmail: '',
  rootFolderName: 'Tanda Terima Berkas - BPR Luwuk',
  autoSync: true
};

let oauthToken = '';
let tokenClient = null;
let gsiReadyPromise = null;
let pendingAuthCallback = null;
let syncTimer = null;
let retryTimer = null;
let isSyncing = false;
let hasPendingSync = false;

function toggleMobileSyncBar() {
  const bar = document.getElementById('syncBarDetails');
  const btn = document.getElementById('btnToggleSyncBar');
  if (!bar) return;
  const isHidden = bar.classList.contains('hidden');
  if (isHidden) {
    bar.classList.remove('hidden');
    bar.classList.add('flex');
    if (btn) btn.textContent = 'Sync ▴';
  } else {
    bar.classList.add('hidden');
    bar.classList.remove('flex');
    if (btn) btn.textContent = 'Sync ▾';
  }
}

function showToast(message, type = 'info') {
  const banner = document.getElementById('toastBanner');
  const dot = document.getElementById('toastDot');
  const msg = document.getElementById('toastMessage');
  if (!banner || !dot || !msg) return;

  msg.textContent = message;
  dot.className = 'w-2.5 h-2.5 rounded-full shrink-0 ' + (
    type === 'error' ? 'bg-rose-400' :
    type === 'warn' ? 'bg-amber-400' : 'bg-emerald-400'
  );

  banner.classList.remove('hidden');
  clearTimeout(banner._hideTimeout);
  banner._hideTimeout = setTimeout(() => {
    banner.classList.add('hidden');
  }, 3600);
}

function setSyncStatus(text, state = 'idle') {
  const dot = document.getElementById('syncDot');
  const label = document.getElementById('syncStatusText');
  if (!dot || !label) return;

  label.textContent = text;
  if (state === 'syncing') {
    dot.className = 'w-2 h-2 rounded-full bg-sky-400 animate-pulse';
  } else if (state === 'ok') {
    dot.className = 'w-2 h-2 rounded-full bg-emerald-400';
  } else if (state === 'error') {
    dot.className = 'w-2 h-2 rounded-full bg-rose-400';
  } else {
    dot.className = 'w-2 h-2 rounded-full bg-amber-400';
  }
}

function handleOpenWorksheetClick(event) {
  const id = (googleConfig.spreadsheetId || '').trim();
  if (!id || id === 'AUTO_CREATE' || !googleConfig.sheetLocked) {
    if (event) event.preventDefault();
    showToast('Worksheet belum dibuat. Klik tombol + Buat Spreadsheet Baru terlebih dahulu.', 'warn');
    return false;
  }
  return true;
}

function updateSheetHeaderUI() {
  const rawId = (googleConfig.spreadsheetId || '').trim();
  const id = (rawId && rawId !== 'AUTO_CREATE') ? rawId : '';
  const isLocked = Boolean(id && googleConfig.sheetLocked);

  const infoEl = document.getElementById('activeSheetInfo');
  const linkEl = document.getElementById('openSheetLink');
  const createBtn = document.getElementById('btnCreateSpreadsheet');
  const modalCreateBtn = document.getElementById('btnModalCreateSheet');
  const cfgIdInput = document.getElementById('cfgSpreadsheetId');
  const lockBadge = document.getElementById('cfgSheetLockBadge');
  const connectBtn = document.getElementById('btnConnectGoogle');
  const accountEl = document.getElementById('connectedAccountInfo');
  const driveLinkEl = document.getElementById('openDriveFolderLink');

  if (infoEl) {
    infoEl.textContent = isLocked
      ? `Sheet ID (Terkunci): ${id}${googleConfig.sheetName ? ` (${googleConfig.sheetName})` : ''}`
      : 'Sheet ID: Belum Dibuat';
  }

  if (linkEl) {
    if (isLocked) {
      linkEl.href = googleConfig.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/edit`;
      linkEl.target = '_blank';
      linkEl.rel = 'noopener noreferrer';
      linkEl.textContent = 'Buka Worksheet';
      linkEl.title = 'Buka file Google Sheets pertama yang sudah dikunci';
      linkEl.className = 'inline-block bg-slate-700 hover:bg-slate-600 text-white px-2.5 py-1 md:px-3 md:py-1.5 rounded-md font-medium transition';
    } else {
      linkEl.href = '#';
      linkEl.removeAttribute('target');
      linkEl.removeAttribute('rel');
      linkEl.textContent = 'Buka Worksheet (Belum Ada)';
      linkEl.title = 'Belum ada worksheet: klik + Buat Spreadsheet Baru terlebih dahulu';
      linkEl.className = 'inline-block bg-slate-800 text-slate-400 border border-slate-700 cursor-not-allowed px-2.5 py-1 md:px-3 md:py-1.5 rounded-md font-medium transition';
    }
  }

  if (createBtn) {
    if (isLocked) {
      createBtn.disabled = true;
      createBtn.textContent = 'Worksheet Terkunci';
      createBtn.title = 'Worksheet pertama sudah dibuat dan dikunci permanen';
      createBtn.className = 'bg-slate-800 text-emerald-300 border border-emerald-700/60 cursor-not-allowed px-2.5 py-1 md:px-3 md:py-1.5 rounded-md font-semibold transition';
    } else {
      createBtn.disabled = false;
      createBtn.textContent = '+ Buat Spreadsheet Baru';
      createBtn.title = 'Buat folder Drive & file Google Sheets baru lengkap dengan format tabel';
      createBtn.className = 'bg-emerald-600 hover:bg-emerald-500 text-white px-2.5 py-1 md:px-3 md:py-1.5 rounded-md font-semibold transition';
    }
  }

  if (modalCreateBtn) {
    if (isLocked) {
      modalCreateBtn.disabled = true;
      modalCreateBtn.textContent = 'Worksheet Sudah Terkunci';
      modalCreateBtn.className = 'px-4 py-2 rounded-lg bg-slate-300 text-slate-600 text-xs font-semibold cursor-not-allowed';
    } else {
      modalCreateBtn.disabled = false;
      modalCreateBtn.textContent = '+ Simpan & Buat Spreadsheet Baru';
      modalCreateBtn.className = 'px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold';
    }
  }

  if (cfgIdInput) {
    cfgIdInput.readOnly = isLocked;
    if (isLocked) {
      cfgIdInput.classList.add('bg-slate-100', 'text-slate-600', 'cursor-not-allowed');
    } else {
      cfgIdInput.classList.remove('bg-slate-100', 'text-slate-600', 'cursor-not-allowed');
    }
  }

  if (lockBadge) {
    if (isLocked) {
      lockBadge.textContent = 'Terkunci Permanen';
      lockBadge.className = 'text-[10px] font-semibold px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800';
    } else {
      lockBadge.textContent = 'Belum Dibuat';
      lockBadge.className = 'text-[10px] font-semibold px-1.5 py-0.5 rounded bg-slate-200 text-slate-700';
    }
  }

  const email = (googleConfig.connectedEmail || '').trim();
  const folderName = (googleConfig.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk').trim();
  const folderId = (googleConfig.folderId || '').trim();

  if (accountEl) {
    if (email) {
      accountEl.textContent = `Akun: ${email}`;
      accountEl.className = 'inline-flex items-center gap-1 px-2 py-0.5 md:px-2.5 md:py-1 rounded-full bg-emerald-950/80 text-emerald-300 border border-emerald-700/70 font-medium truncate max-w-[260px]';
    } else if (googleConfig.webhookUrl) {
      accountEl.textContent = 'Akun: Web App Terhubung';
      accountEl.className = 'inline-flex items-center gap-1 px-2 py-0.5 md:px-2.5 md:py-1 rounded-full bg-indigo-950/80 text-indigo-300 border border-indigo-700/70 font-medium truncate max-w-[260px]';
    } else {
      accountEl.textContent = 'Akun: Belum Terhubung';
      accountEl.className = 'inline-flex items-center gap-1 px-2 py-0.5 md:px-2.5 md:py-1 rounded-full bg-slate-800/80 text-slate-400 border border-slate-700/80 font-medium truncate max-w-[260px]';
    }
  }

  if (driveLinkEl) {
    driveLinkEl.textContent = `Drive: ${folderName}`;
    driveLinkEl.href = googleConfig.folderUrl
      ? googleConfig.folderUrl
      : (folderId ? `https://drive.google.com/drive/folders/${encodeURIComponent(folderId)}` : 'https://drive.google.com/drive/my-drive');
  }

  if (connectBtn) {
    if (oauthToken) {
      connectBtn.textContent = email ? `Terhubung (${email})` : 'Akun Google Terhubung';
      connectBtn.className = 'bg-emerald-400 hover:bg-emerald-300 text-slate-950 font-semibold px-2 py-0.5 md:px-2.5 md:py-1 rounded transition';
    } else {
      connectBtn.textContent = 'Hubungkan Akun Google';
      connectBtn.className = 'bg-amber-500 hover:bg-amber-400 text-slate-950 font-semibold px-2 py-0.5 md:px-2.5 md:py-1 rounded transition';
    }
  }

  updateShareableDeviceLinkPreview();
}

function updateShareableDeviceLinkPreview() {
  const input = document.getElementById('shareableDeviceLinkPreview');
  if (!input) return;
  const webhookEl = document.getElementById('cfgWebhookUrl');
  const sheetIdEl = document.getElementById('cfgSpreadsheetId');
  const sheetNameEl = document.getElementById('cfgSheetName');

  const webhook = webhookEl ? webhookEl.value.trim() : (googleConfig.webhookUrl || '');
  const sheetId = sheetIdEl ? sheetIdEl.value.trim() : (googleConfig.spreadsheetId || '');
  const sheetName = sheetNameEl ? sheetNameEl.value.trim() : (googleConfig.sheetName || '');

  const base = `${window.location.origin}${window.location.pathname}`;
  const params = new URLSearchParams();
  if (webhook) params.set('webhook', webhook);
  if (sheetId && sheetId !== 'AUTO_CREATE') params.set('sheetId', sheetId);
  if (sheetName) params.set('sheetName', sheetName);

  const qs = params.toString();
  input.value = qs ? `${base}?${qs}` : base;
}

function copyShareableDeviceLink() {
  updateShareableDeviceLinkPreview();
  const input = document.getElementById('shareableDeviceLinkPreview');
  if (!input || !input.value) return;
  input.select();
  input.setSelectionRange(0, 99999);
  try {
    document.execCommand('copy');
    showToast('Link perangkat lain berhasil disalin!');
  } catch (_) {
    showToast('Gagal menyalin link otomatis.', 'error');
  }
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

function saveGoogleConfigStorage() {
  localStorage.setItem(CONFIG_KEY, JSON.stringify(googleConfig));
  updateSheetHeaderUI();
}

function toggleAutoSyncSetting(checked) {
  googleConfig.autoSync = Boolean(checked);
  saveGoogleConfigStorage();
  if (googleConfig.autoSync) {
    setSyncStatus('Auto-Sync Otomatis Aktif', 'ok');
    scheduleAutoSync();
  } else {
    setSyncStatus('Auto-Sync Dijeda (Lokal Aktif)', 'idle');
  }
}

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

function copyAppsScriptCode() {
  const textarea = document.createElement('textarea');
  textarea.value = APPS_SCRIPT_TEMPLATE;
  document.body.appendChild(textarea);
  textarea.select();
  try {
    document.execCommand('copy');
    showToast('Kode Google Apps Script berhasil disalin!');
  } catch (_) {
    showToast('Gagal menyalin kode otomatis.', 'error');
  }
  document.body.removeChild(textarea);
}

function loadGsiScript() {
  if (window.google && window.google.accounts && window.google.accounts.oauth2) {
    return Promise.resolve(true);
  }
  if (gsiReadyPromise) {
    return gsiReadyPromise;
  }
  gsiReadyPromise = new Promise((resolve) => {
    const existing = document.getElementById('gsiScript');
    if (existing) {
      existing.addEventListener('load', () => resolve(Boolean(window.google && window.google.accounts && window.google.accounts.oauth2)), { once: true });
      existing.addEventListener('error', () => resolve(false), { once: true });
      setTimeout(() => {
        if (window.google && window.google.accounts && window.google.accounts.oauth2) {
          resolve(true);
        }
      }, 1500);
      return;
    }
    const script = document.createElement('script');
    script.id = 'gsiScriptDynamic';
    script.src = 'https://accounts.google.com/gsi/client';
    script.async = true;
    script.defer = true;
    script.onload = () => resolve(Boolean(window.google && window.google.accounts && window.google.accounts.oauth2));
    script.onerror = () => resolve(false);
    document.head.appendChild(script);
  });
  return gsiReadyPromise;
}

function ensureTokenClient() {
  if (!googleConfig.clientId) return false;
  if (!window.google || !window.google.accounts || !window.google.accounts.oauth2) return false;

  try {
    tokenClient = window.google.accounts.oauth2.initTokenClient({
      client_id: googleConfig.clientId,
      scope: 'https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.file',
      callback: (resp) => {
        if (resp && resp.access_token) {
          oauthToken = resp.access_token;
          updateSheetHeaderUI();
          setSyncStatus('Terhubung ke Akun Google', 'ok');
          showToast('Akun Google berhasil terhubung!');
          if (typeof pendingAuthCallback === 'function') {
            const cb = pendingAuthCallback;
            pendingAuthCallback = null;
            cb();
          }
        } else {
          const errMsg = (resp && resp.error_description) || (resp && resp.error) || 'Gagal mendapatkan token Google';
          setSyncStatus(errMsg, 'error');
          showToast(`Koneksi Google gagal: ${errMsg}`, 'error');
        }
      },
      error_callback: (err) => {
        const detail = (err && (err.message || err.type)) || 'Popup diblokir atau origin tidak diizinkan';
        setSyncStatus('Gagal membuka login Google', 'error');
        showToast(`Login Google gagal: ${detail}. Pastikan origin (${window.location.origin}) terdaftar di Google Cloud Console.`, 'error');
      }
    });
    return true;
  } catch (err) {
    setSyncStatus('Client ID tidak valid', 'error');
    showToast(`Kesalahan inisialisasi OAuth: ${err.message}`, 'error');
    return false;
  }
}

async function connectGoogle(onSuccess = null) {
  pendingAuthCallback = onSuccess;

  if (!googleConfig.clientId) {
    openGoogleSettings();
    showToast('Masukkan Google OAuth 2.0 Client ID (atau tempel Apps Script Web App URL).', 'warn');
    return;
  }

  if (window.location.protocol === 'file:') {
    setSyncStatus('Origin file:// tidak didukung OAuth Google', 'warn');
    showToast('Google OAuth tidak mengizinkan file://. Jalankan lewat https:// atau Apps Script Web App URL.', 'warn');
    openGoogleSettings();
    return;
  }

  setSyncStatus('Menyiapkan login Google...', 'syncing');
  const ready = await loadGsiScript();
  if (!ready || !ensureTokenClient()) {
    setSyncStatus('Layanan Google OAuth gagal dimuat', 'error');
    showToast('Gagal memuat layanan login Google. Periksa koneksi internet atau pemblokir script.', 'error');
    return;
  }

  try {
    tokenClient.requestAccessToken({ prompt: oauthToken ? '' : 'consent' });
  } catch (err) {
    setSyncStatus('Gagal meminta akses Google', 'error');
    showToast(`Tidak dapat membuka jendela login Google: ${err.message}`, 'error');
  }
}

async function ensureOAuthDriveFolderId() {
  if (!oauthToken) return '';
  if (googleConfig.folderId) {
    googleConfig.folderUrl = `https://drive.google.com/drive/folders/${encodeURIComponent(googleConfig.folderId)}`;
    return googleConfig.folderId;
  }

  const folderName = (googleConfig.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk').trim();
  const escapedName = folderName.replace(/\\/g, '\\\\').replace(/'/g, "\\'");

  try {
    const query = `name = '${escapedName}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false`;
    const searchRes = await fetch(`https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name,webViewLink)&pageSize=5`, {
      headers: { Authorization: `Bearer ${oauthToken}` }
    });
    if (searchRes.ok) {
      const searchData = await searchRes.json();
      if (Array.isArray(searchData.files) && searchData.files.length > 0) {
        const found = searchData.files[0];
        googleConfig.folderId = found.id;
        googleConfig.folderUrl = found.webViewLink || `https://drive.google.com/drive/folders/${encodeURIComponent(found.id)}`;
        saveGoogleConfigStorage();
        return found.id;
      }
    }
  } catch (_) {}

  const createFolderRes = await fetch('https://www.googleapis.com/drive/v3/files?fields=id,name,webViewLink', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${oauthToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder'
    })
  });

  if (!createFolderRes.ok) return '';
  const createdFolder = await createFolderRes.json();
  if (createdFolder && createdFolder.id) {
    googleConfig.folderId = createdFolder.id;
    googleConfig.folderUrl = createdFolder.webViewLink || `https://drive.google.com/drive/folders/${encodeURIComponent(createdFolder.id)}`;
    saveGoogleConfigStorage();
    return createdFolder.id;
  }
  return '';
}

async function moveSpreadsheetToFolderViaOAuth(fileId, targetFolderId) {
  if (!oauthToken || !fileId || !targetFolderId) return;
  try {
    const metaRes = await fetch(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?fields=parents`, {
      headers: { Authorization: `Bearer ${oauthToken}` }
    });
    if (!metaRes.ok) return;
    const meta = await metaRes.json();
    const parents = Array.isArray(meta.parents) ? meta.parents : [];
    if (parents.includes(targetFolderId)) return;
    const prevParents = parents.join(',');
    const url = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?addParents=${encodeURIComponent(targetFolderId)}${prevParents ? `&removeParents=${encodeURIComponent(prevParents)}` : ''}`;
    await fetch(url, {
      method: 'PATCH',
      headers: { Authorization: `Bearer ${oauthToken}` }
    });
  } catch (_) {}
}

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

function sendViaHiddenForm(url, payloadObj) {
  return new Promise((resolve) => {
    const iframeName = 'gas_sync_frame_' + Date.now() + '_' + Math.floor(Math.random() * 1000);
    const iframe = document.createElement('iframe');
    iframe.name = iframeName;
    iframe.style.display = 'none';
    document.body.appendChild(iframe);

    const form = document.createElement('form');
    form.method = 'POST';
    form.action = url;
    form.target = iframeName;
    form.style.display = 'none';

    const input = document.createElement('input');
    input.type = 'hidden';
    input.name = 'payload';
    input.value = JSON.stringify(payloadObj);
    form.appendChild(input);

    document.body.appendChild(form);

    let settled = false;
    const finish = (result) => {
      if (settled) return;
      settled = true;
      clearTimeout(timeoutId);
      setTimeout(() => {
        form.remove();
        iframe.remove();
      }, 1500);
      resolve(result);
    };

    const timeoutId = setTimeout(() => {
      finish({ ok: true, mode: 'form_post' });
    }, 4500);

    iframe.addEventListener('load', () => {
      finish({ ok: true, mode: 'form_post' });
    }, { once: true });

    form.submit();
  });
}

async function sendWebhookPayload(extraPayload = {}) {
  if (!googleConfig.webhookUrl) return null;
  const body = {
    spreadsheetId: googleConfig.spreadsheetId || '',
    sheetName: googleConfig.sheetName || '',
    folderId: googleConfig.folderId || '',
    rootFolderName: googleConfig.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk',
    token: googleConfig.accessTokenSecret || '',
    mainTitle: document.getElementById('docMainTitle').value,
    subTitle: document.getElementById('docSubTitle').value,
    rows,
    ...extraPayload
  };

  try {
    const response = await fetch(googleConfig.webhookUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body)
    });
    const text = await response.text();
    try {
      return JSON.parse(text);
    } catch (_) {
      return { ok: response.ok, raw: text };
    }
  } catch (_) {
    return await sendViaHiddenForm(googleConfig.webhookUrl, body);
  }
}

function scheduleRetry() {
  clearTimeout(retryTimer);
  retryTimer = setTimeout(() => {
    if (googleConfig.autoSync && googleConfig.sheetLocked) {
      flushSyncQueue(true);
    }
  }, 4000);
}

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

function scheduleAutoSync() {
  if (!googleConfig.autoSync) return;
  clearTimeout(syncTimer);
  setSyncStatus('Menunggu auto-sync...', 'syncing');
  syncTimer = setTimeout(() => {
    flushSyncQueue(true);
  }, 800);
}

async function syncToGoogleSheets(isSilent = false) {
  clearTimeout(syncTimer);
  await flushSyncQueue(isSilent);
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

async function pullFromGoogleSheets() {
  try {
    if (googleConfig.webhookUrl) {
      const url = new URL(googleConfig.webhookUrl);
      if (googleConfig.spreadsheetId) url.searchParams.set('sheetId', googleConfig.spreadsheetId);
      if (googleConfig.sheetName) url.searchParams.set('sheetName', googleConfig.sheetName);

      const res = await fetch(url.toString(), { method: 'GET' });
      const data = await res.json();
      if (data && data.ok === false) throw new Error(data.error || 'Gagal memuat data');

      if (!googleConfig.sheetLocked && data && data.spreadsheetId) {
        googleConfig.spreadsheetId = data.spreadsheetId;
        googleConfig.sheetLocked = true;
      }
      if (data && data.spreadsheetUrl && !googleConfig.spreadsheetUrl) {
        googleConfig.spreadsheetUrl = data.spreadsheetUrl;
      }
      if (data && data.folderId && !googleConfig.folderId) {
        googleConfig.folderId = data.folderId;
      }
      if (data && data.folderUrl && !googleConfig.folderUrl) {
        googleConfig.folderUrl = data.folderUrl;
      }
      saveGoogleConfigStorage();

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

async function createSpreadsheetInDrive() {
  if (googleConfig.sheetLocked && googleConfig.spreadsheetId) {
    showToast('Worksheet pertama sudah dibuat & dikunci permanen. Gunakan tombol Buka Worksheet.', 'warn');
    return;
  }

  const title1 = document.getElementById('docMainTitle').value || 'TANDA TERIMA PERMINTAAN DAN PEMERIKSAAN BERKAS';
  const title2 = document.getElementById('docSubTitle').value || 'BPR MODERN EXPRES CABANG LUWUK';
  const defaultName = `${title1} - ${title2} (${new Date().toISOString().slice(0, 10)})`;

  if (googleConfig.webhookUrl) {
    try {
      setSyncStatus('Membuat folder & Worksheet baru...', 'syncing');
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
        setSyncStatus('Folder & Worksheet dibuat, ID terkunci permanen', 'ok');
        showToast('Folder Drive & Worksheet baru berhasil dibuat dan ID otomatis terkunci!');
      } else {
        setSyncStatus('Permintaan buat worksheet terkirim', 'ok');
        showToast('Worksheet diproses. Silakan muat ulang dalam beberapa detik.', 'info');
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
    setSyncStatus('Membuat folder & Worksheet di Google Drive...', 'syncing');
    const targetFolderId = await ensureOAuthDriveFolderId();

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

    if (targetFolderId) {
      await moveSpreadsheetToFolderViaOAuth(newId, targetFolderId);
    }

    const initialValues = buildSheetValues(5);
    await syncViaOAuth();
    await formatNewSpreadsheetViaApi(newId, numericSheetId, initialValues.length);

    setSyncStatus('Folder & Worksheet dibuat, ID terkunci permanen', 'ok');
    showToast('Folder Drive & Worksheet baru berhasil dibuat lengkap dengan format tabel!');
  } catch (err) {
    setSyncStatus('Gagal membuat spreadsheet', 'error');
    showToast(`Gagal membuat spreadsheet: ${err.message}`, 'error');
  }
}

function initCanvasPad(canvasId) {
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  let drawing = false;
  let hasInk = false;

  function resizeCanvas() {
    const rect = canvas.getBoundingClientRect();
    if (rect.width === 0) return;
    const temp = hasInk ? canvas.toDataURL() : '';
    canvas.width = rect.width * 2;
    canvas.height = rect.height * 2;
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.scale(2, 2);
    ctx.lineWidth = 1.8;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.strokeStyle = '#0f172a';
    if (temp) {
      const img = new Image();
      img.onload = () => {
        ctx.drawImage(img, 0, 0, rect.width, rect.height);
        hasInk = true;
      };
      img.src = temp;
    }
  }

  function getPos(e) {
    const rect = canvas.getBoundingClientRect();
    const clientX = e.touches ? e.touches[0].clientX : e.clientX;
    const clientY = e.touches ? e.touches[0].clientY : e.clientY;
    return { x: clientX - rect.left, y: clientY - rect.top };
  }

  function start(e) {
    e.preventDefault();
    drawing = true;
    hasInk = true;
    const pos = getPos(e);
    ctx.beginPath();
    ctx.moveTo(pos.x, pos.y);
  }

  function move(e) {
    if (!drawing) return;
    e.preventDefault();
    const pos = getPos(e);
    ctx.lineTo(pos.x, pos.y);
    ctx.stroke();
  }

  function end() {
    drawing = false;
  }

  canvas.addEventListener('mousedown', start);
  canvas.addEventListener('mousemove', move);
  window.addEventListener('mouseup', end);
  canvas.addEventListener('touchstart', start, { passive: false });
  canvas.addEventListener('touchmove', move, { passive: false });
  canvas.addEventListener('touchend', end);

  pads[canvasId] = {
    canvas,
    ctx,
    resize: resizeCanvas,
    clear: () => {
      const rect = canvas.getBoundingClientRect();
      ctx.clearRect(0, 0, rect.width || canvas.width, rect.height || canvas.height);
      hasInk = false;
    },
    isEmpty: () => !hasInk,
    toDataURL: () => (hasInk ? canvas.toDataURL('image/png') : ''),
    loadDataURL: (url) => {
      const rect = canvas.getBoundingClientRect();
      ctx.clearRect(0, 0, rect.width || canvas.width, rect.height || canvas.height);
      hasInk = false;
      if (!url) return;
      const img = new Image();
      img.onload = () => {
        ctx.drawImage(img, 0, 0, rect.width || canvas.width / 2, rect.height || canvas.height / 2);
        hasInk = true;
      };
      img.src = url;
    }
  };

  setTimeout(resizeCanvas, 50);
  window.addEventListener('resize', resizeCanvas);
}

function clearPad(id) {
  if (pads[id]) pads[id].clear();
}

function createBlankRow() {
  return {
    jenis: '',
    tglDiminta: '',
    jmlDiminta: '',
    tglTerima: '',
    jmlTerima: '',
    namaTerimaSerah: '',
    ttdTerimaSerah: '',
    namaTerimaTerima: '',
    ttdTerimaTerima: '',
    tglKembali: '',
    jmlKembali: '',
    namaKembaliSerah: '',
    ttdKembaliSerah: '',
    namaKembaliTerima: '',
    ttdKembaliTerima: '',
    ket: ''
  };
}

function isRowEmpty(r) {
  if (!r) return true;
  return !(
    (r.jenis && r.jenis.trim()) ||
    r.tglDiminta ||
    r.jmlDiminta ||
    r.tglTerima ||
    r.jmlTerima ||
    (r.namaTerimaSerah && r.namaTerimaSerah.trim()) ||
    r.ttdTerimaSerah ||
    (r.namaTerimaTerima && r.namaTerimaTerima.trim()) ||
    r.ttdTerimaTerima ||
    r.tglKembali ||
    r.jmlKembali ||
    (r.namaKembaliSerah && r.namaKembaliSerah.trim()) ||
    r.ttdKembaliSerah ||
    (r.namaKembaliTerima && r.namaKembaliTerima.trim()) ||
    r.ttdKembaliTerima ||
    (r.ket && r.ket.trim())
  );
}

function ensureTrailingBlankRow() {
  if (rows.length === 0 || !isRowEmpty(rows[rows.length - 1])) {
    rows.push(createBlankRow());
  }
}

function saveState(triggerSync = true) {
  ensureTrailingBlankRow();
  const payload = {
    mainTitle: document.getElementById('docMainTitle').value,
    subTitle: document.getElementById('docSubTitle').value,
    rows
  };
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
  } catch (err) {
    console.warn('localStorage penuh:', err);
  }
  const counter = document.getElementById('rowCounter');
  if (counter) counter.textContent = `Total: ${rows.length} baris`;
  if (triggerSync) {
    scheduleAutoSync();
  }
}

function handleTitleOrCellChange() {
  saveState(true);
}

function loadState() {
  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY));
    if (saved && Array.isArray(saved.rows)) {
      rows = saved.rows;
      if (saved.mainTitle) document.getElementById('docMainTitle').value = saved.mainTitle;
      if (saved.subTitle) document.getElementById('docSubTitle').value = saved.subTitle;
    }
  } catch (e) {
    console.warn('Gagal memuat data lokal:', e);
  }
  if (rows.length === 0) {
    rows = [createBlankRow(), createBlankRow(), createBlankRow()];
  }
  ensureTrailingBlankRow();
  renderTable();
  const counter = document.getElementById('rowCounter');
  if (counter) counter.textContent = `Total: ${rows.length} baris`;
}

function addEmptyRows(count) {
  const n = Math.max(1, parseInt(count, 10) || 1);
  for (let i = 0; i < n; i++) {
    rows.push(createBlankRow());
  }
  saveState(false);
  renderTable();
  showToast(`+${n} baris baru ditambahkan.`);
}

function deleteRow(index) {
  if (index < 0 || index >= rows.length) return;
  rows.splice(index, 1);
  if (rows.length === 0) rows.push(createBlankRow());
  saveState(true);
  renderTable();
  showToast(`Baris #${index + 1} dihapus.`);
}

function openClearConfirmModal() {
  const modal = document.getElementById('clearConfirmModal');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
}

function closeClearConfirmModal() {
  const modal = document.getElementById('clearConfirmModal');
  modal.classList.add('hidden');
  modal.classList.remove('flex');
}

function confirmClearAllRows() {
  rows = [createBlankRow(), createBlankRow(), createBlankRow()];
  closeClearConfirmModal();
  saveState(true);
  renderTable();
  showToast('Semua baris telah dikosongkan.');
}

function updateField(index, field, value) {
  if (!rows[index]) return;
  rows[index][field] = value;
  const neededTrailing = index === rows.length - 1 && !isRowEmpty(rows[index]);
  saveState(true);
  if (neededTrailing) {
    renderTable();
  }
}

function editRowInForm(index) {
  const r = rows[index];
  if (!r) return;
  setViewMode('form');

  document.getElementById('editIndex').value = index;
  document.getElementById('formTitle').textContent = `Edit Baris #${index + 1}`;
  const badge = document.getElementById('editBadge');
  badge.textContent = `Mode Edit #${index + 1}`;
  badge.classList.remove('hidden');

  document.getElementById('fJenis').value = r.jenis || '';
  document.getElementById('fTglDiminta').value = normalizeDateInput(r.tglDiminta);
  document.getElementById('fJmlDiminta').value = r.jmlDiminta || '';
  document.getElementById('fTglTerima').value = normalizeDateInput(r.tglTerima);
  document.getElementById('fJmlTerima').value = r.jmlTerima || '';
  document.getElementById('fNamaTerimaSerah').value = r.namaTerimaSerah || '';
  document.getElementById('fNamaTerimaTerima').value = r.namaTerimaTerima || '';
  document.getElementById('fTglKembali').value = normalizeDateInput(r.tglKembali);
  document.getElementById('fJmlKembali').value = r.jmlKembali || '';
  document.getElementById('fNamaKembaliSerah').value = r.namaKembaliSerah || '';
  document.getElementById('fNamaKembaliTerima').value = r.namaKembaliTerima || '';
  document.getElementById('fKet').value = r.ket || '';

  requestAnimationFrame(() => {
    ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima'].forEach(id => {
      if (pads[id]) pads[id].resize();
    });
    pads['padTerimaSerah']?.loadDataURL(r.ttdTerimaSerah || '');
    pads['padTerimaTerima']?.loadDataURL(r.ttdTerimaTerima || '');
    pads['padKembaliSerah']?.loadDataURL(r.ttdKembaliSerah || '');
    pads['padKembaliTerima']?.loadDataURL(r.ttdKembaliTerima || '');
  });

  document.getElementById('formPanel').scrollIntoView({ behavior: 'smooth' });
}

function resetForm() {
  document.getElementById('entryForm').reset();
  document.getElementById('editIndex').value = '-1';
  document.getElementById('formTitle').textContent = 'Form Input Berkas Baru';
  document.getElementById('editBadge').classList.add('hidden');
  ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima'].forEach(clearPad);
}

function saveFromForm(e) {
  e.preventDefault();
  const idx = parseInt(document.getElementById('editIndex').value, 10);
  const item = {
    jenis: document.getElementById('fJenis').value.trim(),
    tglDiminta: document.getElementById('fTglDiminta').value,
    jmlDiminta: document.getElementById('fJmlDiminta').value,
    tglTerima: document.getElementById('fTglTerima').value,
    jmlTerima: document.getElementById('fJmlTerima').value,
    namaTerimaSerah: document.getElementById('fNamaTerimaSerah').value.trim(),
    ttdTerimaSerah: pads['padTerimaSerah'] ? pads['padTerimaSerah'].toDataURL() : '',
    namaTerimaTerima: document.getElementById('fNamaTerimaTerima').value.trim(),
    ttdTerimaTerima: pads['padTerimaTerima'] ? pads['padTerimaTerima'].toDataURL() : '',
    tglKembali: document.getElementById('fTglKembali').value,
    jmlKembali: document.getElementById('fJmlKembali').value,
    namaKembaliSerah: document.getElementById('fNamaKembaliSerah').value.trim(),
    ttdKembaliSerah: pads['padKembaliSerah'] ? pads['padKembaliSerah'].toDataURL() : '',
    namaKembaliTerima: document.getElementById('fNamaKembaliTerima').value.trim(),
    ttdKembaliTerima: pads['padKembaliTerima'] ? pads['padKembaliTerima'].toDataURL() : '',
    ket: document.getElementById('fKet').value.trim()
  };

  let targetRowNumber = 1;
  if (idx >= 0 && idx < rows.length) {
    rows[idx] = item;
    targetRowNumber = idx + 1;
  } else {
    const firstEmptyIdx = rows.findIndex(r => isRowEmpty(r));
    if (firstEmptyIdx !== -1) {
      rows[firstEmptyIdx] = item;
      targetRowNumber = firstEmptyIdx + 1;
    } else {
      rows.push(item);
      targetRowNumber = rows.length;
    }
  }

  saveState(true);
  renderTable();
  resetForm();
  setViewMode('sheet');
  showToast(`Berkas tersimpan di Baris #${targetRowNumber}.`);
}

function openSigModal(rowIndex, nameField, sigField, label) {
  activeModalTarget = { rowIndex, nameField, sigField };
  document.getElementById('modalTitle').textContent = `${label} (Baris #${rowIndex + 1})`;
  document.getElementById('modalNameInput').value = rows[rowIndex][nameField] || '';
  const modal = document.getElementById('sigModal');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
  setTimeout(() => {
    pads['modalPad']?.resize();
    pads['modalPad']?.loadDataURL(rows[rowIndex][sigField] || '');
  }, 30);
}

function closeSigModal() {
  const modal = document.getElementById('sigModal');
  modal.classList.add('hidden');
  modal.classList.remove('flex');
  activeModalTarget = null;
}

function saveSigModal() {
  if (!activeModalTarget) return;
  const { rowIndex, nameField, sigField } = activeModalTarget;
  rows[rowIndex][nameField] = document.getElementById('modalNameInput').value.trim();
  rows[rowIndex][sigField] = pads['modalPad'] ? pads['modalPad'].toDataURL() : '';
  saveState(true);
  renderTable();
  closeSigModal();
  showToast(`Nama & TTD Baris #${rowIndex + 1} disimpan.`);
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function renderSigCell(index, nameField, sigField, label) {
  const name = rows[index][nameField];
  const sig = rows[index][sigField];
  return `
    <div class="sig-box-cell" onclick="openSigModal(${index}, '${nameField}', '${sigField}', '${label}')" title="Klik untuk isi Nama &amp; Tanda Tangan">
      ${sig ? `<img src="${sig}" class="sig-thumb" alt="TTD" />` : `<span class="no-print text-[10px] text-blue-600 font-medium">+ Isi TTD</span>`}
      ${name ? `<span class="font-semibold text-[11px] text-slate-800 mt-0.5 leading-tight">${escapeHtml(name)}</span>` : ''}
    </div>
  `;
}

function renderTable() {
  const tbody = document.getElementById('tableBody');
  const query = (document.getElementById('searchBox').value || '').toLowerCase().trim();
  tbody.innerHTML = '';

  rows.forEach((r, idx) => {
    if (query) {
      const hay = `${r.jenis} ${r.namaTerimaSerah} ${r.namaTerimaTerima} ${r.namaKembaliSerah} ${r.namaKembaliTerima} ${r.ket}`.toLowerCase();
      if (!hay.includes(query)) return;
    }

    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="text-center font-semibold text-slate-600">${idx + 1}</td>
      <td><input type="text" class="cell-input font-medium" value="${escapeHtml(r.jenis)}" oninput="updateField(${idx}, 'jenis', this.value)" /></td>
      <td><input type="date" class="cell-input text-center" value="${escapeHtml(normalizeDateInput(r.tglDiminta))}" oninput="updateField(${idx}, 'tglDiminta', this.value)" /></td>
      <td><input type="number" class="cell-input text-center" value="${escapeHtml(r.jmlDiminta)}" oninput="updateField(${idx}, 'jmlDiminta', this.value)" /></td>
      <td><input type="date" class="cell-input text-center" value="${escapeHtml(normalizeDateInput(r.tglTerima))}" oninput="updateField(${idx}, 'tglTerima', this.value)" /></td>
      <td><input type="number" class="cell-input text-center" value="${escapeHtml(r.jmlTerima)}" oninput="updateField(${idx}, 'jmlTerima', this.value)" /></td>
      <td>${renderSigCell(idx, 'namaTerimaSerah', 'ttdTerimaSerah', 'Diterima - Menyerahkan')}</td>
      <td>${renderSigCell(idx, 'namaTerimaTerima', 'ttdTerimaTerima', 'Diterima - Menerima')}</td>
      <td><input type="date" class="cell-input text-center" value="${escapeHtml(normalizeDateInput(r.tglKembali))}" oninput="updateField(${idx}, 'tglKembali', this.value)" /></td>
      <td><input type="number" class="cell-input text-center" value="${escapeHtml(r.jmlKembali)}" oninput="updateField(${idx}, 'jmlKembali', this.value)" /></td>
      <td>${renderSigCell(idx, 'namaKembaliSerah', 'ttdKembaliSerah', 'Dikembalikan - Menyerahkan')}</td>
      <td>${renderSigCell(idx, 'namaKembaliTerima', 'ttdKembaliTerima', 'Dikembalikan - Menerima')}</td>
      <td><input type="text" class="cell-input" value="${escapeHtml(r.ket)}" oninput="updateField(${idx}, 'ket', this.value)" /></td>
      <td class="no-print text-center">
        <div class="flex items-center justify-center gap-1">
          <button type="button" onclick="editRowInForm(${idx})" title="Edit di Form" class="px-1.5 py-0.5 bg-amber-100 hover:bg-amber-200 text-amber-800 rounded text-[10px] font-semibold">Edit</button>
          <button type="button" onclick="deleteRow(${idx})" title="Hapus Baris" class="px-1.5 py-0.5 bg-red-100 hover:bg-red-200 text-red-700 rounded text-[10px] font-semibold">Hapus</button>
        </div>
      </td>
    `;
    tbody.appendChild(tr);
  });

  const counter = document.getElementById('rowCounter');
  if (counter) counter.textContent = `Total: ${rows.length} baris`;
}

function setViewMode(mode) {
  const formPanel = document.getElementById('formPanel');
  const sheetPanel = document.getElementById('sheetPanel');
  const btns = {
    sheet: document.getElementById('btnViewSheet'),
    form: document.getElementById('btnViewForm')
  };
  Object.values(btns).forEach(b => {
    if (!b) return;
    b.classList.remove('bg-blue-600', 'text-white');
    b.classList.add('text-slate-300');
  });
  const activeMode = mode === 'form' ? 'form' : 'sheet';
  if (btns[activeMode]) {
    btns[activeMode].classList.add('bg-blue-600', 'text-white');
    btns[activeMode].classList.remove('text-slate-300');
  }

  if (activeMode === 'sheet') {
    formPanel.classList.add('hidden');
    sheetPanel.classList.remove('hidden');
    sheetPanel.className = 'w-full lg:col-span-12 bg-white rounded-lg sm:rounded-xl shadow-sm border border-slate-200 p-2 sm:p-3 md:p-4 sheet-container';
  } else {
    sheetPanel.classList.add('hidden');
    formPanel.classList.remove('hidden');
    formPanel.className = 'no-print w-full lg:col-span-8 lg:col-start-3 bg-white rounded-lg sm:rounded-xl shadow-sm border border-slate-200 p-2.5 sm:p-5';
  }

  ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima'].forEach(id => {
    if (pads[id]) pads[id].resize();
  });
}

window.addEventListener('DOMContentLoaded', () => {
  ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima', 'modalPad'].forEach(initCanvasPad);
  setViewMode('sheet');
  loadGoogleConfig();
  loadState();
  if (googleConfig.webhookUrl && googleConfig.sheetLocked) {
    pullFromGoogleSheets();
  }
  loadGsiScript().then((ok) => {
    if (ok && googleConfig.clientId) {
      ensureTokenClient();
    }
  });
});
