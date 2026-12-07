const STORAGE_KEY = 'bpr_luwuk_tanda_terima_v5';
const CONFIG_KEY = 'bpr_luwuk_google_config_v5';
const DEFAULT_SPREADSHEET_ID = '';

const APPS_SCRIPT_TEMPLATE = `function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents)
      ? e.postData.contents
      : ((e && e.parameter && e.parameter.payload) ? e.parameter.payload : '{}');
    const data = JSON.parse(raw || '{}');
    const props = PropertiesService.getScriptProperties();

    let ss = null;
    const targetSheetId = (data.spreadsheetId && data.spreadsheetId !== 'AUTO_CREATE')
      ? data.spreadsheetId
      : (props.getProperty('AUTO_SPREADSHEET_ID') || '');

    if (targetSheetId) {
      ss = SpreadsheetApp.openById(targetSheetId);
      props.setProperty('AUTO_SPREADSHEET_ID', ss.getId());
    } else {
      ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) {
        const title = data.spreadsheetTitle || ((data.mainTitle || 'Tanda Terima Berkas') + ' - ' + (data.subTitle || 'BPR Modern Expres Cabang Luwuk'));
        ss = SpreadsheetApp.create(title);
      }
      props.setProperty('AUTO_SPREADSHEET_ID', ss.getId());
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
  (rows || []).forEach(function(r, i) {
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
  sheet.clearContents();
  if (sheet.getMaxRows() < values.length + 10) {
    sheet.insertRowsAfter(sheet.getMaxRows(), values.length + 10 - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < COLS) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), COLS - sheet.getMaxColumns());
  }
  sheet.getRange(1, 1, values.length, COLS).setValues(values);
}

function writeSignaturesSheet(ss, targetSheetName, rows) {
  const sigSheetName = '_TTD_DATA';
  let sigSheet = ss.getSheetByName(sigSheetName);
  if (!sigSheet) {
    sigSheet = ss.insertSheet(sigSheetName);
    sigSheet.hideSheet();
  }
  const values = [['sheetName', 'rowIndex', 'ttdTerimaSerah', 'ttdTerimaTerima', 'ttdKembaliSerah', 'ttdKembaliTerima']];
  (rows || []).forEach(function(r, i) {
    if (r.ttdTerimaSerah || r.ttdTerimaTerima || r.ttdKembaliSerah || r.ttdKembaliTerima) {
      values.push([
        targetSheetName || '',
        i,
        r.ttdTerimaSerah || '',
        r.ttdTerimaTerima || '',
        r.ttdKembaliSerah || '',
        r.ttdKembaliTerima || ''
      ]);
    }
  });
  sigSheet.clearContents();
  if (sigSheet.getMaxRows() < values.length + 5) {
    sigSheet.insertRowsAfter(sigSheet.getMaxRows(), values.length + 5 - sigSheet.getMaxRows());
  }
  sigSheet.getRange(1, 1, values.length, 6).setValues(values);
}

function readSignaturesMap(ss, targetSheetName) {
  const map = {};
  const sigSheet = ss.getSheetByName('_TTD_DATA');
  if (!sigSheet) return map;
  const lastRow = sigSheet.getLastRow();
  if (lastRow < 2) return map;
  const vals = sigSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  vals.forEach(function(r) {
    const sName = String(r[0] || '');
    if (targetSheetName && sName && sName !== targetSheetName) return;
    const idx = Number(r[1]);
    if (!isNaN(idx)) {
      map[idx] = {
        ttdTerimaSerah: String(r[2] || ''),
        ttdTerimaTerima: String(r[3] || ''),
        ttdKembaliSerah: String(r[4] || ''),
        ttdKembaliTerima: String(r[5] || '')
      };
    }
  });
  return map;
}

function formatCellDateYMD(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz || Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, tz || Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return str;
}

function doGet(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const p = (e && e.parameter) ? e.parameter : {};
    const sheetId = p.sheetId || props.getProperty('AUTO_SPREADSHEET_ID') || '';
    let ss = sheetId ? SpreadsheetApp.openById(sheetId) : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return jsonOut({ ok: true, rows: [], hasSpreadsheet: false });
    }
    const targetFolder = getTargetDriveFolder(p.folderId || '', p.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk');
    let ownerEmail = '';
    try {
      ownerEmail = Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '';
    } catch (_) {}
    const sheet = p.sheetName
      ? (ss.getSheetByName(p.sheetName) || ss.getSheets()[0])
      : ss.getSheets()[0];
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const sigMap = readSignaturesMap(ss, sheet.getName());
    const lastRow = sheet.getLastRow();
    const mainTitle = lastRow >= 1 ? String(sheet.getRange(1, 1).getValue() || '') : '';
    const subTitle = lastRow >= 2 ? String(sheet.getRange(2, 1).getValue() || '') : '';
    const rows = [];
    if (lastRow >= 6) {
      const vals = sheet.getRange(6, 1, lastRow - 5, 13).getValues();
      vals.forEach(function(r, idx) {
        const jenis = String(r[1] || '').trim();
        const hasAny = r.some(function(c) { return String(c || '').trim() !== ''; });
        if (!hasAny) return;
        const sigs = sigMap[idx] || {};
        rows.push({
          jenis: jenis || String(r[1] || ''),
          tglDiminta: formatCellDateYMD(r[2], tz),
          jmlDiminta: String(r[3] || ''),
          tglTerima: formatCellDateYMD(r[4], tz),
          jmlTerima: String(r[5] || ''),
          namaTerimaSerah: String(r[6] || ''),
          ttdTerimaSerah: sigs.ttdTerimaSerah || '',
          namaTerimaTerima: String(r[7] || ''),
          ttdTerimaTerima: sigs.ttdTerimaTerima || '',
          tglKembali: formatCellDateYMD(r[8], tz),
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
      ownerEmail: ownerEmail,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      folderId: targetFolder ? targetFolder.getId() : '',
      folderName: targetFolder ? targetFolder.getName() : (p.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk'),
      folderUrl: targetFolder ? targetFolder.getUrl() : '',
      mainTitle: mainTitle,
      subTitle: subTitle,
      rows: rows
    });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function getTargetDriveFolder(folderId, folderName) {
  if (folderId) {
    try {
      return DriveApp.getFolderById(folderId);
    } catch (_) {}
  }
  return getOrCreateFolder(null, folderName || 'Tanda Terima Berkas - BPR Luwuk');
}

function ensureFileInFolder(fileId, targetFolder) {
  try {
    const file = DriveApp.getFileById(fileId);
    const parents = file.getParents();
    let alreadyInTarget = false;
    while (parents.hasNext()) {
      const p = parents.next();
      if (p.getId() === targetFolder.getId()) {
        alreadyInTarget = true;
      }
    }
    if (!alreadyInTarget) {
      file.moveTo(targetFolder);
    }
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
  connectedEmail: '',
  spreadsheetId: DEFAULT_SPREADSHEET_ID,
  spreadsheetUrl: '',
  sheetName: '',
  folderId: '',
  folderUrl: '',
  rootFolderName: 'Tanda Terima Berkas - BPR Luwuk',
  autoOrganize: true,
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

function loadGsiScript() {
  if (window.google && window.google.accounts && window.google.accounts.oauth2) {
    return Promise.resolve(true);
  }
  if (gsiReadyPromise) {
    return gsiReadyPromise;
  }
  gsiReadyPromise = new Promise((resolve) => {
    try {
      const existing = document.getElementById('gsiScript');
      if (existing) {
        existing.addEventListener('load', () => resolve(Boolean(window.google && window.google.accounts && window.google.accounts.oauth2)), { once: true });
        existing.addEventListener('error', () => resolve(false), { once: true });
      }
      const script = document.createElement('script');
      script.src = 'https://accounts.google.com/gsi/client';
      script.async = true;
      script.defer = true;
      script.onload = () => {
        resolve(Boolean(window.google && window.google.accounts && window.google.accounts.oauth2));
      };
      script.onerror = () => resolve(false);
      document.head.appendChild(script);
    } catch (err) {
      console.warn('Gagal memuat GSI script:', err);
      resolve(false);
    }
  });
  return gsiReadyPromise;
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
  const badge = document.getElementById('syncStatusBadge');
  const dot = document.getElementById('syncDot');
  const label = document.getElementById('syncStatusText');
  if (!badge || !dot || !label) return;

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

function buildShareableDeviceLink() {
  try {
    const url = new URL(window.location.href);
    url.searchParams.delete('webhook');
    url.searchParams.delete('sheetId');
    url.searchParams.delete('sheetName');
    if (googleConfig.webhookUrl) url.searchParams.set('webhook', googleConfig.webhookUrl);
    if (googleConfig.spreadsheetId) url.searchParams.set('sheetId', googleConfig.spreadsheetId);
    if (googleConfig.sheetName) url.searchParams.set('sheetName', googleConfig.sheetName);
    return url.toString();
  } catch (_) {
    return window.location.href;
  }
}

function updateShareableDeviceLinkPreview() {
  const el = document.getElementById('shareableDeviceLinkPreview');
  if (!el) return;
  const hookVal = document.getElementById('cfgWebhookUrl')?.value?.trim() || googleConfig.webhookUrl || '';
  const sheetVal = document.getElementById('cfgSpreadsheetId')?.value?.trim() || googleConfig.spreadsheetId || '';
  const nameVal = document.getElementById('cfgSheetName')?.value?.trim() || googleConfig.sheetName || '';
  try {
    const url = new URL(window.location.href);
    url.searchParams.delete('webhook');
    url.searchParams.delete('sheetId');
    url.searchParams.delete('sheetName');
    if (hookVal) url.searchParams.set('webhook', hookVal);
    if (sheetVal) url.searchParams.set('sheetId', sheetVal);
    if (nameVal) url.searchParams.set('sheetName', nameVal);
    el.value = url.toString();
  } catch (_) {
    el.value = buildShareableDeviceLink();
  }
}

function copyShareableDeviceLink() {
  updateShareableDeviceLinkPreview();
  const el = document.getElementById('shareableDeviceLinkPreview');
  if (!el) return;
  el.select();
  try {
    document.execCommand('copy');
    showToast('Link lintas perangkat berhasil disalin!');
  } catch (_) {
    showToast('Gagal menyalin link otomatis.', 'error');
  }
}

function handleOpenWorksheetClick(event) {
  const id = (googleConfig.spreadsheetId || '').trim();
  const savedUrl = (googleConfig.spreadsheetUrl || '').trim();
  if ((savedUrl && savedUrl.startsWith('https://docs.google.com/spreadsheets/')) || (id && id !== 'AUTO_CREATE')) {
    return true;
  }
  if (event && typeof event.preventDefault === 'function') {
    event.preventDefault();
  }
  openGoogleSettings();
  showToast('Spreadsheet ID belum diatur. Tempelkan Spreadsheet ID Google Sheets Anda lalu klik Simpan.', 'warn');
  return false;
}

function updateSheetHeaderUI() {
  const id = (googleConfig.spreadsheetId || '').trim();
  const savedUrl = (googleConfig.spreadsheetUrl || '').trim();
  const email = (googleConfig.connectedEmail || '').trim();
  const folderId = (googleConfig.folderId || '').trim();
  const folderUrl = (googleConfig.folderUrl || '').trim();
  const folderName = (googleConfig.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk').trim();

  const infoEl = document.getElementById('activeSheetInfo');
  const linkEl = document.getElementById('openSheetLink');
  const connectBtn = document.getElementById('btnConnectGoogle');
  const accountEl = document.getElementById('connectedAccountInfo');
  const driveLinkEl = document.getElementById('openDriveFolderLink');

  if (accountEl) {
    if (email) {
      accountEl.textContent = `Akun: ${email}`;
      accountEl.className = 'inline-flex items-center gap-1 px-2 py-0.5 md:px-2.5 md:py-1 rounded-full bg-slate-800/80 text-emerald-300 border border-emerald-700/60 font-medium truncate max-w-[260px]';
    } else if (googleConfig.webhookUrl) {
      accountEl.textContent = 'Akun: Web App Aktif (Sinkron untuk cek email)';
      accountEl.className = 'inline-flex items-center gap-1 px-2 py-0.5 md:px-2.5 md:py-1 rounded-full bg-slate-800/80 text-amber-300 border border-slate-700/80 font-medium truncate max-w-[260px]';
    } else {
      accountEl.textContent = 'Akun: Belum Terhubung';
      accountEl.className = 'inline-flex items-center gap-1 px-2 py-0.5 md:px-2.5 md:py-1 rounded-full bg-slate-800/80 text-slate-400 border border-slate-700/80 font-medium truncate max-w-[260px]';
    }
  }

  if (driveLinkEl) {
    driveLinkEl.textContent = `Drive: ${folderName}`;
    if (folderUrl && folderUrl.startsWith('https://drive.google.com/')) {
      driveLinkEl.href = folderUrl;
    } else if (folderId) {
      driveLinkEl.href = `https://drive.google.com/drive/folders/${encodeURIComponent(folderId)}`;
    } else {
      driveLinkEl.href = 'https://drive.google.com/drive/my-drive';
    }
  }

  if (infoEl) {
    infoEl.textContent = id
      ? `Sheet ID: ${id}${googleConfig.sheetName ? ` (${googleConfig.sheetName})` : ''}`
      : 'Sheet ID: Belum Diatur';
  }
  if (linkEl) {
    if (savedUrl && savedUrl.startsWith('https://docs.google.com/spreadsheets/')) {
      linkEl.href = savedUrl;
    } else if (id && id !== 'AUTO_CREATE') {
      linkEl.href = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/edit`;
    } else {
      linkEl.href = 'https://docs.google.com/spreadsheets/u/0/';
    }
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

function loadGoogleConfig() {
  try {
    const saved = JSON.parse(localStorage.getItem(CONFIG_KEY));
    if (saved && typeof saved === 'object') {
      googleConfig = { ...googleConfig, ...saved };
    }
    const params = new URLSearchParams(window.location.search || '');
    const qWebhook = (params.get('webhook') || '').trim();
    const qSheetId = (params.get('sheetId') || '').trim();
    const qSheetName = (params.get('sheetName') || '').trim();
    let updatedFromUrl = false;
    if (qWebhook) {
      googleConfig.webhookUrl = qWebhook;
      updatedFromUrl = true;
    }
    if (qSheetId) {
      googleConfig.spreadsheetId = qSheetId;
      updatedFromUrl = true;
    }
    if (qSheetName) {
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
  const prevSheetId = googleConfig.spreadsheetId;
  googleConfig.webhookUrl = document.getElementById('cfgWebhookUrl').value.trim();
  googleConfig.accessTokenSecret = document.getElementById('cfgAccessToken').value.trim();
  googleConfig.clientId = document.getElementById('cfgClientId').value.trim();
  googleConfig.spreadsheetId = document.getElementById('cfgSpreadsheetId').value.trim();
  if (googleConfig.spreadsheetId !== prevSheetId) {
    googleConfig.spreadsheetUrl = '';
  }
  googleConfig.sheetName = document.getElementById('cfgSheetName').value.trim();
  googleConfig.rootFolderName = document.getElementById('cfgRootFolderName').value.trim() || 'Tanda Terima Berkas - BPR Luwuk';
  googleConfig.folderId = document.getElementById('cfgFolderId').value.trim();

  if (googleConfig.webhookUrl && !/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/i.test(googleConfig.webhookUrl)) {
    showToast('Peringatan: pastikan Web App URL berakhiran /exec dari menu Deploy Web app.', 'warn');
  }

  saveGoogleConfigStorage();
  closeGoogleSettings();
  showToast('Pengaturan Google Drive & Sheet tersimpan.');

  if (googleConfig.webhookUrl && googleConfig.autoSync) {
    syncToGoogleSheets(false);
  } else if (andConnect && googleConfig.clientId && !googleConfig.webhookUrl) {
    connectGoogle();
  } else if (googleConfig.autoSync) {
    scheduleAutoSync();
  }
}

function copyAppsScriptCode() {
  const textarea = document.createElement('textarea');
  textarea.value = APPS_SCRIPT_TEMPLATE;
  document.body.appendChild(textarea);
  textarea.select();
  try {
    document.execCommand('copy');
    showToast('Kode Google Apps Script berhasil disalin!');
  } catch (err) {
    showToast('Gagal menyalin kode otomatis.', 'error');
  }
  document.body.removeChild(textarea);
}

function ensureTokenClient() {
  if (!googleConfig.clientId) return false;
  if (!window.google || !window.google.accounts || !window.google.accounts.oauth2) return false;

  try {
    tokenClient = window.google.accounts.oauth2.initTokenClient({
      client_id: googleConfig.clientId,
      scope: 'https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.file https://www.googleapis.com/auth/userinfo.email',
      callback: async (resp) => {
        if (resp && resp.access_token) {
          oauthToken = resp.access_token;
          try {
            const profileRes = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
              headers: { Authorization: `Bearer ${oauthToken}` }
            });
            if (profileRes.ok) {
              const profile = await profileRes.json();
              if (profile && profile.email) {
                googleConfig.connectedEmail = profile.email;
                saveGoogleConfigStorage();
              }
            }
          } catch (_) {}
          updateSheetHeaderUI();
          setSyncStatus('Terhubung ke Akun Google', 'ok');
          showToast(googleConfig.connectedEmail ? `Terhubung sebagai ${googleConfig.connectedEmail}` : 'Akun Google berhasil terhubung!');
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
    showToast('Masukkan Google OAuth 2.0 Client ID (atau pakai Apps Script Web App URL tanpa Client ID).', 'warn');
    return;
  }

  if (window.location.protocol === 'file:') {
    setSyncStatus('Origin file:// tidak didukung OAuth Google', 'warn');
    showToast('Google OAuth tidak mengizinkan file://. Jalankan lewat http://localhost atau server web, atau gunakan Apps Script Web App URL.', 'warn');
    openGoogleSettings();
    return;
  }

  setSyncStatus('Menyiapkan login Google...', 'syncing');
  const ready = await loadGsiScript();
  if (!ready || !ensureTokenClient()) {
    setSyncStatus('Layanan Google OAuth gagal dimuat', 'error');
    showToast('Gagal memuat layanan login Google. Periksa koneksi internet atau pemblokir iklan/script.', 'error');
    return;
  }

  try {
    tokenClient.requestAccessToken({ prompt: oauthToken ? '' : 'consent' });
  } catch (err) {
    setSyncStatus('Gagal meminta akses Google', 'error');
    showToast(`Tidak dapat membuka jendela login Google: ${err.message}`, 'error');
  }
}

function buildSheetValues() {
  const title1 = document.getElementById('docMainTitle').value || 'TANDA TERIMA PERMINTAAN DAN PEMERIKSAAN BERKAS';
  const title2 = document.getElementById('docSubTitle').value || 'BPR MODERN EXPRES CABANG LUWUK';
  const values = [
    [title1],
    [title2],
    [],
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
  return values;
}

async function syncViaOAuth() {
  const spreadsheetId = googleConfig.spreadsheetId || DEFAULT_SPREADSHEET_ID;
  if (!spreadsheetId) {
    throw new Error('Spreadsheet ID belum diisi. Silakan isi Spreadsheet ID Google Sheets Anda di Pengaturan.');
  }

  const sheetName = googleConfig.sheetName || 'Tanda Terima';
  const range = `${sheetName}!A1:M${Math.max(10, buildSheetValues().length + 5)}`;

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
    body: JSON.stringify({ values: buildSheetValues() })
  });

  if (!res.ok) {
    throw new Error(`HTTP ${res.status}`);
  }
}

function scheduleRetry() {
  clearTimeout(retryTimer);
  retryTimer = setTimeout(() => {
    if (googleConfig.autoSync) {
      flushSyncQueue(true);
    }
  }, 4000);
}

async function flushSyncQueue(isSilent = true) {
  if (isSyncing) {
    hasPendingSync = true;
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
      if (res && res.spreadsheetId && res.spreadsheetId !== googleConfig.spreadsheetId) {
        googleConfig.spreadsheetId = res.spreadsheetId;
      }
      if (res && res.spreadsheetUrl) {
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
      setSyncStatus('Tersimpan Lokal (Isi Web App URL / Login Google untuk Cloud)', 'idle');
      if (!isSilent) {
        openGoogleSettings();
        showToast('Atur Apps Script Web App URL atau hubungkan Akun Google dulu.', 'warn');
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

async function pullFromGoogleSheets() {
  if (!oauthToken && !googleConfig.webhookUrl) {
    if (googleConfig.clientId) {
      connectGoogle(() => pullFromGoogleSheets());
    } else {
      openGoogleSettings();
      showToast('Hubungkan Akun Google atau isi Apps Script Web App URL dulu.', 'warn');
    }
    return;
  }

  if (!oauthToken && googleConfig.webhookUrl) {
    try {
      setSyncStatus('Memuat data terbaru dari Google Sheet...', 'syncing');
      const url = new URL(googleConfig.webhookUrl);
      if (googleConfig.spreadsheetId) url.searchParams.set('sheetId', googleConfig.spreadsheetId);
      if (googleConfig.sheetName) url.searchParams.set('sheetName', googleConfig.sheetName);
      const res = await fetch(url.toString(), { method: 'GET' });
      const data = await res.json();
      if (data && data.ok === false) throw new Error(data.error || 'Gagal memuat data');
      if (data && data.spreadsheetId && !googleConfig.spreadsheetId) {
        googleConfig.spreadsheetId = data.spreadsheetId;
      }
      if (data && data.spreadsheetUrl) {
        googleConfig.spreadsheetUrl = data.spreadsheetUrl;
      }
      if (data && data.ownerEmail) {
        googleConfig.connectedEmail = data.ownerEmail;
      }
      if (data && data.folderId) {
        googleConfig.folderId = data.folderId;
      }
      if (data && data.folderName) {
        googleConfig.rootFolderName = data.folderName;
      }
      if (data && data.folderUrl) {
        googleConfig.folderUrl = data.folderUrl;
      }
      saveGoogleConfigStorage();
      if (data && data.mainTitle) document.getElementById('docMainTitle').value = data.mainTitle;
      if (data && data.subTitle) document.getElementById('docSubTitle').value = data.subTitle;
      const pulled = Array.isArray(data.rows) ? data.rows : [];
      const prevRows = Array.isArray(rows) ? rows : [];
      let restoredLocalSigCount = 0;
      rows = pulled.length
        ? pulled.map((r, i) => {
            const localMatch = prevRows[i] || prevRows.find(p => p && p.jenis && p.jenis.trim() === String(r.jenis || '').trim()) || {};
            const merged = {
              ...r,
              tglDiminta: normalizeDateInput(r.tglDiminta),
              tglTerima: normalizeDateInput(r.tglTerima),
              tglKembali: normalizeDateInput(r.tglKembali),
              ttdTerimaSerah: r.ttdTerimaSerah || localMatch.ttdTerimaSerah || '',
              ttdTerimaTerima: r.ttdTerimaTerima || localMatch.ttdTerimaTerima || '',
              ttdKembaliSerah: r.ttdKembaliSerah || localMatch.ttdKembaliSerah || '',
              ttdKembaliTerima: r.ttdKembaliTerima || localMatch.ttdKembaliTerima || ''
            };
            if ((!r.ttdTerimaSerah && merged.ttdTerimaSerah) ||
                (!r.ttdTerimaTerima && merged.ttdTerimaTerima) ||
                (!r.ttdKembaliSerah && merged.ttdKembaliSerah) ||
                (!r.ttdKembaliTerima && merged.ttdKembaliTerima)) {
              restoredLocalSigCount++;
            }
            return merged;
          })
        : (prevRows.length ? prevRows : [createBlankRow()]);
      saveState(restoredLocalSigCount > 0);
      renderTable();
      setSyncStatus('Data tersinkron dari Google Sheet', 'ok');
      showToast(`Berhasil memuat ${rows.length} baris dari Google Sheet.`);
      return;
    } catch (err) {
      setSyncStatus('Gagal memuat dari Sheet', 'error');
      showToast(`Gagal memuat data via Web App: ${err.message}`, 'error');
      return;
    }
  }

  if (!oauthToken) {
    showToast('Tarik data langsung dari Sheets API membutuhkan koneksi OAuth Google.', 'warn');
    return;
  }

  try {
    setSyncStatus('Menarik data dari Google Sheets...', 'syncing');
    const sheetName = googleConfig.sheetName || 'Sheet1';
    const spreadsheetId = googleConfig.spreadsheetId || DEFAULT_SPREADSHEET_ID;
    if (!spreadsheetId) {
      throw new Error('Spreadsheet ID belum diisi.');
    }
    const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(`${sheetName}!A6:M`)}`;
    const res = await fetch(url, { headers: { Authorization: `Bearer ${oauthToken}` } });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    const values = data.values || [];

    const pulled = values
      .filter(r => Array.isArray(r) && r.some(cell => String(cell || '').trim() !== ''))
      .map((r, i) => {
        const localMatch = rows[i] || {};
        return {
          jenis: String(r[1] || ''),
          tglDiminta: normalizeDateInput(r[2]),
          jmlDiminta: String(r[3] || ''),
          tglTerima: normalizeDateInput(r[4]),
          jmlTerima: String(r[5] || ''),
          namaTerimaSerah: String(r[6] || ''),
          ttdTerimaSerah: localMatch.ttdTerimaSerah || '',
          namaTerimaTerima: String(r[7] || ''),
          ttdTerimaTerima: localMatch.ttdTerimaTerima || '',
          tglKembali: normalizeDateInput(r[8]),
          jmlKembali: String(r[9] || ''),
          namaKembaliSerah: String(r[10] || ''),
          ttdKembaliSerah: localMatch.ttdKembaliSerah || '',
          namaKembaliTerima: String(r[11] || ''),
          ttdKembaliTerima: localMatch.ttdKembaliTerima || '',
          ket: String(r[12] || '')
        };
      });

    rows = pulled.length ? pulled : [createBlankRow()];
    saveState(false);
    renderTable();
    setSyncStatus('Data ditarik dari Google Sheets', 'ok');
    showToast(`Berhasil menarik ${rows.length} baris dari Google Sheets.`);
  } catch (err) {
    setSyncStatus('Gagal menarik data', 'error');
    showToast(`Gagal menarik data: ${err.message}`, 'error');
  }
}

async function createSpreadsheetInDrive() {
  showToast('Fitur buat spreadsheet baru telah dimatikan. Aplikasi menggunakan Spreadsheet yang Anda hubungkan.', 'warn');
}

async function backupToGoogleDrive() {
  if (googleConfig.webhookUrl) {
    try {
      setSyncStatus('Mengunggah backup ke Google Drive...', 'syncing');
      const res = await sendWebhookPayload({
        action: 'backup_drive',
        saveDriveBackup: true
      });
      if (res && res.ok === false) throw new Error(res.error || 'Gagal backup');
      setSyncStatus('Backup tersimpan di Google Drive', 'ok');
      showToast('Backup berhasil dikirim ke Google Drive!');
      return;
    } catch (err) {
      showToast(`Gagal backup via Web App: ${err.message}`, 'error');
    }
  }

  if (!oauthToken) {
    if (googleConfig.clientId) {
      connectGoogle(() => backupToGoogleDrive());
    } else {
      openGoogleSettings();
      showToast('Atur Web App URL atau hubungkan Akun Google untuk backup ke Drive.', 'warn');
    }
    return;
  }

  try {
    setSyncStatus('Mengunggah JSON ke Google Drive...', 'syncing');
    const stamp = new Date().toISOString().replace(/[:.]/g, '-');
    const payload = JSON.stringify({
      mainTitle: document.getElementById('docMainTitle').value,
      subTitle: document.getElementById('docSubTitle').value,
      rows
    }, null, 2);

    const metadata = {
      name: `backup-tanda-terima-${stamp}.json`,
      mimeType: 'application/json'
    };
    const targetFolderId = await ensureOAuthDriveFolderId();
    if (targetFolderId) {
      metadata.parents = [targetFolderId];
    }

    const boundary = '-------314159265358979323846';
    const multipartBody =
      `--${boundary}\r\n` +
      `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
      `${JSON.stringify(metadata)}\r\n` +
      `--${boundary}\r\n` +
      `Content-Type: application/json\r\n\r\n` +
      `${payload}\r\n` +
      `--${boundary}--`;

    const uploadRes = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${oauthToken}`,
        'Content-Type': `multipart/related; boundary=${boundary}`
      },
      body: multipartBody
    });

    if (!uploadRes.ok) throw new Error(`HTTP ${uploadRes.status}`);
    setSyncStatus('Backup tersimpan di Google Drive', 'ok');
    showToast('File backup JSON berhasil diunggah ke folder Google Drive!');
  } catch (err) {
    setSyncStatus('Gagal backup ke Drive', 'error');
    showToast(`Gagal backup ke Drive: ${err.message}`, 'error');
  }
}

async function ensureOAuthDriveFolderId() {
  if (!oauthToken) return '';
  if (googleConfig.folderId) return googleConfig.folderId;
  const folderName = (googleConfig.rootFolderName || 'Tanda Terima Berkas - BPR Luwuk').trim();
  const q = `mimeType='application/vnd.google-apps.folder' and name='${folderName.replace(/'/g, "\\'")}' and trashed=false`;
  const searchRes = await fetch(`https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(q)}&fields=files(id,name)`, {
    headers: { Authorization: `Bearer ${oauthToken}` }
  });
  if (searchRes.ok) {
    const searchData = await searchRes.json();
    if (searchData.files && searchData.files.length > 0) {
      googleConfig.folderId = searchData.files[0].id;
      saveGoogleConfigStorage();
      return googleConfig.folderId;
    }
  }
  const createRes = await fetch('https://www.googleapis.com/drive/v3/files', {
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
  if (createRes.ok) {
    const created = await createRes.json();
    if (created && created.id) {
      googleConfig.folderId = created.id;
      saveGoogleConfigStorage();
      return googleConfig.folderId;
    }
  }
  return '';
}

function sendViaHiddenForm(url, payloadObj) {
  return new Promise((resolve, reject) => {
    try {
      const iframeName = 'gas_sync_frame_' + Date.now() + '_' + Math.floor(Math.random() * 10000);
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
      const cleanup = () => {
        setTimeout(() => {
          try { form.remove(); } catch (_) {}
          try { iframe.remove(); } catch (_) {}
        }, 1500);
      };

      const finishOk = (mode = 'form_post') => {
        if (settled) return;
        settled = true;
        clearTimeout(timeoutId);
        cleanup();
        resolve({ ok: true, mode });
      };

      const finishErr = (message) => {
        if (settled) return;
        settled = true;
        clearTimeout(timeoutId);
        cleanup();
        reject(new Error(message));
      };

      const timeoutId = setTimeout(() => {
        finishOk('form_post_timeout');
      }, 8000);

      iframe.addEventListener('load', () => {
        try {
          const doc = iframe.contentDocument || (iframe.contentWindow && iframe.contentWindow.document);
          const rawText = doc && doc.body ? (doc.body.innerText || doc.body.textContent || '').trim() : '';
          if (rawText) {
            try {
              const parsed = JSON.parse(rawText);
              if (parsed && parsed.ok === false) {
                finishErr(parsed.error || 'Apps Script mengembalikan status gagal');
                return;
              }
              if (parsed && parsed.ok === true) {
                if (settled) return;
                settled = true;
                clearTimeout(timeoutId);
                cleanup();
                resolve(parsed);
                return;
              }
            } catch (_) {
              if (/sign in|accounts\.google\.com|service login/i.test(rawText)) {
                finishErr('Akses Web App ditolak. Atur "Who has access: Anyone" pada Deployment Web App.');
                return;
              }
              if (/script function not found|cannot find method|exception/i.test(rawText)) {
                finishErr('Terjadi error di kode Google Apps Script. Periksa eksekusi di menu Apps Script.');
                return;
              }
            }
          }
        } catch (_) {}
        setTimeout(() => finishOk('form_post_loaded'), 500);
      }, { once: true });

      iframe.addEventListener('error', () => {
        finishErr('Gagal memuat respons dari Web App URL. Periksa koneksi internet dan URL.');
      }, { once: true });

      form.submit();
    } catch (err) {
      reject(err);
    }
  });
}

async function sendWebhookPayload(extraPayload = {}) {
  if (!googleConfig.webhookUrl) {
    throw new Error('Google Apps Script Web App URL belum diisi.');
  }
  const body = {
    spreadsheetId: googleConfig.spreadsheetId || 'AUTO_CREATE',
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
      body: JSON.stringify(body),
      redirect: 'follow'
    });
    const text = await response.text();
    try {
      const parsed = JSON.parse(text);
      if (parsed && parsed.ok === false) {
        throw new Error(parsed.error || 'Apps Script menolak permintaan');
      }
      return parsed;
    } catch (parseErr) {
      if (parseErr && parseErr.message && !parseErr.message.includes('JSON')) {
        throw parseErr;
      }
      if (/sign in|accounts\.google\.com|service login/i.test(text)) {
        throw new Error('Akses Web App memerlukan login. Setel "Who has access: Anyone".');
      }
      if (!response.ok) {
        throw new Error(`HTTP ${response.status}`);
      }
      return { ok: true, raw: text };
    }
  } catch (err) {
    if (err && /Who has access|Apps Script menolak|HTTP 401|HTTP 403/i.test(err.message || '')) {
      throw err;
    }
    return await sendViaHiddenForm(googleConfig.webhookUrl, body);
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
      try {
        const rect = canvas.getBoundingClientRect();
        ctx.clearRect(0, 0, rect.width || canvas.width, rect.height || canvas.height);
        hasInk = false;
      } catch (err) {
        console.warn('Gagal membersihkan canvas:', err);
      }
    },
    isEmpty: () => !hasInk,
    toDataURL: () => {
      try {
        return hasInk ? canvas.toDataURL('image/png') : '';
      } catch (err) {
        console.warn('Gagal mengambil gambar tanda tangan:', err);
        return '';
      }
    },
    loadDataURL: (url) => {
      try {
        const rect = canvas.getBoundingClientRect();
        const w = rect.width || (canvas.width / 2) || 150;
        const h = rect.height || (canvas.height / 2) || 110;
        ctx.clearRect(0, 0, w, h);
        hasInk = false;
        if (!url) return;
        const img = new Image();
        img.onload = () => {
          try {
            ctx.drawImage(img, 0, 0, w, h);
            hasInk = true;
          } catch (drawErr) {
            console.warn('Gagal menggambar tanda tangan tersimpan:', drawErr);
            hasInk = false;
          }
        };
        img.onerror = () => {
          hasInk = false;
        };
        img.src = url;
      } catch (err) {
        console.warn('Gagal memuat tanda tangan:', err);
        hasInk = false;
      }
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
  try {
    const r = rows[index];
    if (!r) return;
    document.getElementById('editIndex').value = index;
    document.getElementById('formTitle').textContent = `Edit Baris #${index + 1}`;
    const badge = document.getElementById('editBadge');
    badge.textContent = `Mode Edit #${index + 1}`;
    badge.classList.remove('hidden');

    document.getElementById('fJenis').value = r.jenis || '';
    document.getElementById('fTglDiminta').value = r.tglDiminta || '';
    document.getElementById('fJmlDiminta').value = r.jmlDiminta || '';
    document.getElementById('fTglTerima').value = r.tglTerima || '';
    document.getElementById('fJmlTerima').value = r.jmlTerima || '';
    document.getElementById('fNamaTerimaSerah').value = r.namaTerimaSerah || '';
    document.getElementById('fNamaTerimaTerima').value = r.namaTerimaTerima || '';
    document.getElementById('fTglKembali').value = r.tglKembali || '';
    document.getElementById('fJmlKembali').value = r.jmlKembali || '';
    document.getElementById('fNamaKembaliSerah').value = r.namaKembaliSerah || '';
    document.getElementById('fNamaKembaliTerima').value = r.namaKembaliTerima || '';
    document.getElementById('fKet').value = r.ket || '';

    setViewMode('form');
    setTimeout(() => {
      ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima'].forEach(id => pads[id]?.resize());
      pads['padTerimaSerah']?.loadDataURL(r.ttdTerimaSerah || '');
      pads['padTerimaTerima']?.loadDataURL(r.ttdTerimaTerima || '');
      pads['padKembaliSerah']?.loadDataURL(r.ttdKembaliSerah || '');
      pads['padKembaliTerima']?.loadDataURL(r.ttdKembaliTerima || '');
    }, 60);
    document.getElementById('formPanel').scrollIntoView({ behavior: 'smooth' });
  } catch (err) {
    console.error('Error saat membuka baris di form:', err);
    showToast('Gagal memuat baris ke form.', 'error');
  }
}

function resetForm() {
  try {
    const form = document.getElementById('entryForm');
    if (form) form.reset();
    document.getElementById('editIndex').value = '-1';
    document.getElementById('formTitle').textContent = 'Form Input Berkas Baru';
    document.getElementById('editBadge').classList.add('hidden');
    ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima'].forEach(clearPad);
  } catch (err) {
    console.error('Error saat mereset form:', err);
  }
}

function saveFromForm(e) {
  if (e && typeof e.preventDefault === 'function') {
    e.preventDefault();
  }
  try {
    const jenisInput = document.getElementById('fJenis');
    const jenisVal = jenisInput ? jenisInput.value.trim() : '';
    if (!jenisVal) {
      showToast('Jenis Dokumen wajib diisi.', 'warn');
      if (jenisInput) jenisInput.focus();
      return;
    }

    const idx = parseInt(document.getElementById('editIndex').value, 10);
    const item = {
      jenis: jenisVal,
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
    if (!Number.isNaN(idx) && idx >= 0 && idx < rows.length) {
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
    showToast(`Berkas tersimpan di Baris #${targetRowNumber}.`);
  } catch (err) {
    console.error('Error saat menyimpan form:', err);
    showToast(`Gagal menyimpan data form: ${err.message}`, 'error');
  }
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

function normalizeDateInput(val) {
  if (!val) return '';
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  const dmy = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return '';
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
  if (!tbody) return;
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
  if (!formPanel || !sheetPanel) return;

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
    sheetPanel.className = 'w-full lg:col-span-12 bg-white rounded-lg sm:rounded-xl shadow-sm border border-slate-200 p-2.5 sm:p-3 md:p-4 sheet-container';
  } else {
    sheetPanel.classList.add('hidden');
    formPanel.classList.remove('hidden');
    formPanel.className = 'no-print w-full lg:col-span-8 lg:col-start-3 bg-white rounded-lg sm:rounded-xl shadow-sm border border-slate-200 p-3 sm:p-5';
  }

  ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima'].forEach(id => {
    if (pads[id]) pads[id].resize();
  });
}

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

function exportXLSX() {
  const aoa = buildSheetValues();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 12 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 12 } },
    { s: { r: 3, c: 0 }, e: { r: 4, c: 0 } },
    { s: { r: 3, c: 1 }, e: { r: 4, c: 1 } },
    { s: { r: 3, c: 2 }, e: { r: 4, c: 2 } },
    { s: { r: 3, c: 3 }, e: { r: 4, c: 3 } },
    { s: { r: 3, c: 4 }, e: { r: 3, c: 7 } },
    { s: { r: 3, c: 8 }, e: { r: 3, c: 11 } },
    { s: { r: 3, c: 12 }, e: { r: 4, c: 12 } }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Tanda Terima');
  XLSX.writeFile(wb, 'tanda-terima-permintaan-dokumen.xlsx');
  showToast('File Excel (.xlsx) berhasil diunduh.');
}

function exportJSON() {
  const payload = {
    mainTitle: document.getElementById('docMainTitle').value,
    subTitle: document.getElementById('docSubTitle').value,
    rows
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'backup-tanda-terima-dokumen.json';
  a.click();
  URL.revokeObjectURL(url);
  showToast('File backup JSON berhasil diunduh.');
}

window.addEventListener('DOMContentLoaded', () => {
  try {
    ['padTerimaSerah', 'padTerimaTerima', 'padKembaliSerah', 'padKembaliTerima', 'modalPad'].forEach(initCanvasPad);
    loadGoogleConfig();
    loadState();
    setViewMode('sheet');
    if (googleConfig.webhookUrl && googleConfig.autoSync) {
      pullFromGoogleSheets();
    }
    loadGsiScript().then((ok) => {
      if (ok && googleConfig.clientId) {
        ensureTokenClient();
      }
    });
  } catch (err) {
    console.error('Error inisialisasi halaman:', err);
  }
});
