/**
 * Money Tracker Rumah Tangga v8.1 (Doff Edition - IDR Only)
 * Single Database Backend via Google Sheets + Web App
 */

const SHEET_NAMES = {
  TRANSAKSI: 'Transaksi',
  DOMPET: 'Dompet',
  KATEGORI: 'Kategori',
  PENGATURAN: 'Pengaturan',
  PRESENCE: 'Presence'
};

function doGet() {
  initDatabase();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Money Tracker Rumah Tangga v8.1')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function initDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let shTrx = ss.getSheetByName(SHEET_NAMES.TRANSAKSI);
  if (!shTrx) {
    shTrx = ss.insertSheet(SHEET_NAMES.TRANSAKSI);
    shTrx.appendRow(['ID', 'Tanggal', 'Tipe', 'Kategori', 'Nominal', 'DompetAsal', 'DompetTujuan', 'Peran', 'Catatan', 'CreatedAt']);
  }

  let shW = ss.getSheetByName(SHEET_NAMES.DOMPET);
  if (!shW) {
    shW = ss.insertSheet(SHEET_NAMES.DOMPET);
    shW.appendRow(['ID', 'Nama', 'Pemilik', 'Tipe', 'SaldoAwal', 'WarnaDoff', 'Aktif']);
    const defaultWallets = [
      ['w1', 'BCA Platinum Prioritas', 'Bersama', 'BANK', 50049358, '#2F4663', true],
      ['w2', 'GoPay Suami', 'Suami', 'E-WALLET', 1062500, '#2E6273', true],
      ['w3', 'Mandiri Suami', 'Suami', 'BANK', 18287705, '#4A5868', true],
      ['w4', 'SeaBank Istri', 'Istri', 'BANK', 7800000, '#9E5C3E', true],
      ['w5', 'ShopeePay Istri', 'Istri', 'E-WALLET', 320000, '#8E433A', true],
      ['w6', 'BNI Bersama', 'Bersama', 'BANK', 1583280, '#3C6A73', true],
      ['w7', 'Kas Tunai Bersama', 'Bersama', 'TUNAI', 1850000, '#3F5D4E', true]
    ];
    shW.getRange(2, 1, defaultWallets.length, 7).setValues(defaultWallets);
  }

  let shCat = ss.getSheetByName(SHEET_NAMES.KATEGORI);
  if (!shCat) {
    shCat = ss.insertSheet(SHEET_NAMES.KATEGORI);
    shCat.appendRow(['ID', 'Tipe', 'Nama', 'Ikon', 'Warna', 'Urutan', 'IsTabungan', 'Aktif']);
    const defaultCats = [
      ['c1', 'Keluar', 'Makanan', '🍽️', '#8A7042', 1, false, true],
      ['c2', 'Keluar', 'Belanja', '🛍️', '#8F4E5A', 2, false, true],
      ['c3', 'Keluar', 'Rumah Tangga', '🏠', '#7D4F5E', 3, false, true],
      ['c4', 'Keluar', 'Utilitas', '⚡', '#3D6C84', 4, false, true],
      ['c5', 'Keluar', 'Pakaian', '👕', '#7C5374', 5, false, true],
      ['c6', 'Keluar', 'Kendaraan', '🚗', '#4C6B73', 6, false, true],
      ['c7', 'Keluar', 'Uang Tunai', '💵', '#466E53', 7, false, true],
      ['c8', 'Keluar', 'Biaya Admin', '🧾', '#5C5470', 8, false, true],
      ['c9', 'Keluar', 'Kesehatan', '❤️', '#8B4A4A', 9, false, true],
      ['c10', 'Keluar', 'Pendidikan', '📘', '#4E5485', 10, false, true],
      ['c11', 'Keluar', 'Hiburan', '⭐', '#876F3C', 11, false, true],
      ['c12', 'Keluar', 'Tabungan Anak', '🧒', '#3A6B78', 12, true, true],
      ['c13', 'Keluar', 'Tabungan Bersama', '🐷', '#3B6E5C', 13, true, true],
      ['ci1', 'Masuk', 'Gaji', '💼', '#3E7056', 1, false, true],
      ['ci2', 'Masuk', 'Bunga & Inv.', '📈', '#7D4D58', 2, false, true],
      ['ci3', 'Masuk', 'Cashback', '🎁', '#3D647D', 3, false, true],
      ['ci4', 'Masuk', 'Transfer Rekening', '⇄', '#4F7194', 4, false, true],
      ['ci5', 'Masuk', 'Lainnya', '➕', '#57536E', 5, false, true]
    ];
    shCat.getRange(2, 1, defaultCats.length, 8).setValues(defaultCats);
  }

  let shSet = ss.getSheetByName(SHEET_NAMES.PENGATURAN);
  if (!shSet) {
    shSet = ss.insertSheet(SHEET_NAMES.PENGATURAN);
    shSet.appendRow(['Key', 'Value']);
    shSet.appendRow(['BUDGET_HARIAN', '350000']);
    shSet.appendRow(['TABUNGAN_ANAK_AWAL', '11000000']);
    shSet.appendRow(['TABUNGAN_BERSAMA_AWAL', '31500000']);
  }

  let shPr = ss.getSheetByName(SHEET_NAMES.PRESENCE);
  if (!shPr) {
    shPr = ss.insertSheet(SHEET_NAMES.PRESENCE);
    shPr.appendRow(['Peran', 'Status', 'LastSeenISO', 'Aktivitas']);
    shPr.appendRow(['Suami', 'Offline', '', '']);
    shPr.appendRow(['Istri', 'Offline', '', '']);
  }
}

function readPresence_(ss) {
  const shPr = ss.getSheetByName(SHEET_NAMES.PRESENCE);
  const presRaw = shPr ? shPr.getDataRange().getValues() : [];
  const presence = {
    Suami: { status: 'Offline', lastSeen: '', aktivitas: '' },
    Istri: { status: 'Offline', lastSeen: '', aktivitas: '' }
  };
  const nowMs = new Date().getTime();
  for (let i = 1; i < presRaw.length; i++) {
    const role = presRaw[i][0];
    if (presence[role]) {
      let status = String(presRaw[i][1] || 'Offline');
      const lastSeen = String(presRaw[i][2] || '');
      const lastMs = lastSeen ? new Date(lastSeen).getTime() : 0;
      if (status !== 'Offline' && (!lastMs || (nowMs - lastMs) > 45000)) {
        status = 'Offline';
      }
      presence[role] = { status, lastSeen, aktivitas: String(presRaw[i][3] || '') };
    }
  }
  return presence;
}

function getAppData() {
  initDatabase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const settingsArr = ss.getSheetByName(SHEET_NAMES.PENGATURAN).getDataRange().getValues();
  const settings = {};
  for (let i = 1; i < settingsArr.length; i++) settings[settingsArr[i][0]] = settingsArr[i][1];

  const walletsRaw = ss.getSheetByName(SHEET_NAMES.DOMPET).getDataRange().getValues();
  const wallets = [];
  for (let i = 1; i < walletsRaw.length; i++) {
    const r = walletsRaw[i];
    if (r[0] && r[6] !== false) {
      wallets.push({
        id: r[0], nama: r[1], pemilik: r[2], tipe: r[3],
        saldoAwal: Number(r[4]) || 0, warna: r[5] || '#2F4663'
      });
    }
  }

  const catsRaw = ss.getSheetByName(SHEET_NAMES.KATEGORI).getDataRange().getValues();
  const categories = [];
  for (let i = 1; i < catsRaw.length; i++) {
    const r = catsRaw[i];
    if (r[0] && r[7] !== false) {
      categories.push({
        id: r[0], tipe: r[1], nama: r[2], ikon: r[3], warna: r[4],
        urutan: Number(r[5]) || 99, isTabungan: r[6] === true || r[6] === 'TRUE'
      });
    }
  }
  categories.sort((a, b) => a.urutan - b.urutan);

  const trxRaw = ss.getSheetByName(SHEET_NAMES.TRANSAKSI).getDataRange().getValues();
  const transactions = [];
  for (let i = 1; i < trxRaw.length; i++) {
    const r = trxRaw[i];
    if (r[0]) {
      let tgl = r[1];
      if (tgl instanceof Date) tgl = Utilities.formatDate(tgl, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      transactions.push({
        id: r[0], tanggal: String(tgl), tipe: r[2], kategori: r[3],
        nominal: Number(r[4]) || 0, dompetAsal: r[5], dompetTujuan: r[6] || '',
        peran: r[7], catatan: r[8] || ''
      });
    }
  }
  transactions.reverse();

  return { settings, wallets, categories, transactions, presence: readPresence_(ss) };
}

function updatePresence(peran, status, aktivitas) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAMES.PRESENCE);
    const data = sh.getDataRange().getValues();
    const nowIso = new Date().toISOString();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === peran) {
        sh.getRange(i + 1, 2, 1, 3).setValues([[status, nowIso, aktivitas || '']]);
        break;
      }
    }
    return readPresence_(ss);
  } finally {
    lock.releaseLock();
  }
}

function addTransaction(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const nominal = Number(payload.nominal) || 0;
    if (nominal <= 0) throw new Error('Nominal harus lebih dari 0.');
    if (payload.tipe === 'Transfer' && payload.dompetAsal === payload.dompetTujuan) {
      throw new Error('Dompet asal dan tujuan transfer tidak boleh sama.');
    }
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSAKSI);
    const id = 'trx_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000);
    sh.appendRow([
      id, payload.tanggal, payload.tipe, payload.kategori,
      nominal, payload.dompetAsal, payload.dompetTujuan || '',
      payload.peran, payload.catatan || '', new Date().toISOString()
    ]);
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function deleteTransactionsBatch(ids) {
  if (!ids || !ids.length) return getAppData();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSAKSI);
    const data = sh.getDataRange().getValues();
    const idSet = new Set(ids);
    for (let i = data.length - 1; i >= 1; i--) {
      if (idSet.has(data[i][0])) sh.deleteRow(i + 1);
    }
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function updateWalletSaldo(walletId, saldoBaru) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.DOMPET);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === walletId) {
        sh.getRange(i + 1, 5).setValue(Number(saldoBaru) || 0);
        break;
      }
    }
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function addWallet(w) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.DOMPET);
    const id = 'w_' + new Date().getTime();
    const warna = w.warna || detectBrandMatteColor(w.nama, w.tipe);
    sh.appendRow([id, w.nama, w.pemilik, w.tipe, Number(w.saldoAwal) || 0, warna, true]);
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function detectBrandMatteColor(nama, tipe) {
  const n = String(nama || '').toLowerCase();
  if (n.includes('bca')) return '#2F4663';
  if (n.includes('mandiri')) return '#4A5868';
  if (n.includes('seabank')) return '#9E5C3E';
  if (n.includes('gopay')) return '#2E6273';
  if (n.includes('shopeepay') || n.includes('shopee')) return '#8E433A';
  if (n.includes('bni')) return '#3C6A73';
  if (n.includes('bri')) return '#35527A';
  if (n.includes('jago')) return '#6E4F7A';
  if (n.includes('ovo')) return '#5A4775';
  if (n.includes('dana')) return '#37678A';
  if (tipe === 'TUNAI') return '#3F5D4E';
  return '#2C333F';
}

function saveCategoryOrder(orderedIds) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.KATEGORI);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const idx = orderedIds.indexOf(data[i][0]);
      if (idx !== -1) sh.getRange(i + 1, 6).setValue(idx + 1);
    }
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function addCategory(cat) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.KATEGORI);
    const id = 'cat_' + new Date().getTime();
    const nextOrder = sh.getLastRow();
    sh.appendRow([id, cat.tipe, cat.nama, cat.ikon || '🏷️', '#4B5563', nextOrder, !!cat.isTabungan, true]);
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function updateSettings(newSettings) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PENGATURAN);
    const data = sh.getDataRange().getValues();
    Object.keys(newSettings).forEach(key => {
      let found = false;
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === key) { sh.getRange(i + 1, 2).setValue(String(newSettings[key])); found = true; break; }
      }
      if (!found) sh.appendRow([key, String(newSettings[key])]);
    });
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}
