/**
 * ============================================================================
 * HEMATKU PRO — GOOGLE APPS SCRIPT BACKEND & TEMPLATE FORMATTER
 * ============================================================================
 * Fitur utama:
 * 1. Sinkronisasi cloud pribadi (ping / pull / push) + deteksi konflik versi.
 * 2. Template Laporan Otomatis 1-Klik ("Rapikan Template Sheet Otomatis" dari
 *    aplikasi web ATAU lewat menu "HematKu Pro" langsung di Google Sheets):
 *    - Dashboard Eksekutif (4 Kartu KPI, Saldo Digital vs Cash, Rekap Bulanan,
 *      Distribusi Kategori, dan 3 Grafik otomatis).
 *    - 10 Sheet terstruktur dengan warna tab, header tegas, zebra striping,
 *      auto-filter, conditional formatting, perataan kolom, & rumus SUM/SUMIF.
 * 3. Menu "HematKu Pro" otomatis muncul di toolbar Google Sheets saat dibuka.
 *
 * Cara pasang / update:
 * 1. Buka Google Sheets -> Ekstensi (Extensions) -> Apps Script.
 * 2. Hapus kode lama, lalu tempel seluruh isi file ini.
 * 3. GANTI nilai SECRET_TOKEN di bawah dengan password rahasia Anda sendiri!
 * 4. Simpan (Ctrl+S).
 * 5. Jika baru pertama kali: Terapkan -> Deployment baru -> Aplikasi web
 *    (Execute as: Saya, Who has access: Siapa saja) -> salin URL /exec.
 *    Jika update kode lama: Terapkan -> Kelola deployment -> Edit (ikon pensil)
 *    -> Versi: Versi baru -> Terapkan (URL /exec tetap sama).
 * ============================================================================
 */

// WAJIB DIGANTI: Gunakan kombinasi huruf + angka minimal 12 karakter yang hanya Anda ketahui
const SECRET_TOKEN = 'GANTI_TOKEN_RAHASIA_HEMATKU_2026';

const STATE_SHEET_NAME = '_AppState';
const CHUNK_SIZE = 40000; // Aman di bawah batas 50.000 karakter/sel Google Sheets
const TIMEZONE = 'Asia/Jakarta';

const ORDERED_SHEET_NAMES = [
  'Ringkasan',
  'Transaksi',
  'Dompet',
  'Pos_Kantong',
  'Tagihan_Rutin',
  'Utang_Piutang',
  'Transfer_Pos',
  'Transfer_Dompet',
  'Rekap_Bulanan',
  'Wishlist'
];

// ============================================================================
// MENU OTOMATIS DI TOOLBAR GOOGLE SHEETS
// ============================================================================
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('HematKu Pro')
      .addItem('Rapikan Template & Grafik (dari Data Sync)', 'rapikanTemplateDariSheet')
      .addItem('Buat Struktur 10 Tabel Kosong', 'buatTemplateKosong')
      .addSeparator()
      .addItem('Kosongkan Semua Data (Reset Total)', 'kosongkanSemuaData')
      .addItem('Cek Status Sinkronisasi', 'cekStatusSync')
      .addToUi();
  } catch (_) {
    // Abaikan jika dipanggil di konteks tanpa UI (misal Web App)
  }
}

function rapikanTemplateDariSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const meta = readCloudState(ss);

  if (!meta.state || !Array.isArray(meta.state.transactions)) {
    ui.alert(
      'Belum Ada Data Sync',
      'Belum ditemukan data di sheet tersembunyi _AppState.\n\n' +
      '• Jika ingin membuat tabel kosong siap pakai dulu, pilih:\n  HematKu Pro → Buat Struktur 10 Tabel Kosong.\n' +
      '• Jika data ada di aplikasi web, klik "Kirim ke Sheets" atau "Rapikan Template Sheet Otomatis" dari aplikasi.',
      ui.ButtonSet.OK
    );
    return;
  }

  const count = writeReadableSheets(ss, meta.state, meta.updatedAt || Date.now(), true);
  ui.alert(
    'Template Berhasil Dirapikan!',
    'Sebanyak ' + count + ' sheet + Dashboard KPI + 3 Grafik otomatis telah ditata ulang berdasarkan data sinkronisasi terbaru.',
    ui.ButtonSet.OK
  );
}

function buatTemplateKosong() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emptyState = {
    transactions: [],
    transfers: [],
    wallets: [
      { id: 'wal_cash', name: 'Tunai / Cash', type: 'cash' },
      { id: 'wal_bank', name: 'Bank BRI', type: 'bank' }
    ],
    walletTransfers: [],
    envelopes: [
      { id: 'env_needs', name: 'Keperluan Hidup', percent: 50, target: 0, rolloverPolicy: 'sweep', sweepTargetId: 'env_saving' },
      { id: 'env_saving', name: 'Nabung & Investasi', percent: 20, target: 15000000, rolloverPolicy: 'carry', sweepTargetId: '' },
      { id: 'env_emergency', name: 'Dana Darurat', percent: 20, target: 20000000, rolloverPolicy: 'carry', sweepTargetId: '' },
      { id: 'env_wants', name: 'Keinginan', percent: 10, target: 0, rolloverPolicy: 'carry', sweepTargetId: '' }
    ],
    debts: [],
    recurringBills: [],
    monthlyClosings: [],
    wishlist: [],
    savedFromCancel: 0,
    limits: { daily: 100000, monthly: 3000000 }
  };

  const count = writeReadableSheets(ss, emptyState, Date.now(), true);
  try {
    SpreadsheetApp.getUi().alert(
      'Struktur Template Dibuat!',
      'Sebanyak ' + count + ' sheet template kosong HematKu Pro telah dibuat lengkap dengan header, format Rupiah, warna tab, filter, dan rumus otomatis.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (_) {}
}

function kosongkanSemuaData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    'Kosongkan Semua Data?',
    'Tindakan ini akan MENGHAPUS seluruh data transaksi, tagihan, utang/piutang, transfer, dan data sync di _AppState, lalu membangun ulang 10 sheet kosong yang rapi.\n\nLanjutkan?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) return;

  try {
    const stateSheet = ss.getSheetByName(STATE_SHEET_NAME);
    if (stateSheet) {
      stateSheet.clear();
    }
  } catch (_) {}

  buatTemplateKosong();
  ui.alert(
    'Semua Data Dikosongkan',
    'Data sync (_AppState) dan seluruh 10 sheet telah dikosongkan ke kondisi awal yang rapi.',
    ui.ButtonSet.OK
  );
}

function cekStatusSync() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const meta = readCloudState(ss);
  if (!meta.state) {
    ui.alert('Status Sinkronisasi', 'Belum ada data tersimpan di spreadsheet ini (_AppState kosong).', ui.ButtonSet.OK);
    return;
  }
  const s = meta.state;
  const lastSync = meta.updatedAt
    ? Utilities.formatDate(new Date(meta.updatedAt), TIMEZONE, 'yyyy-MM-dd HH:mm:ss') + ' WIB'
    : 'Tidak diketahui';
  ui.alert(
    'Status Sinkronisasi HematKu Pro',
    'Spreadsheet: ' + ss.getName() + '\n' +
    'Terakhir Sync: ' + lastSync + '\n\n' +
    '• Transaksi: ' + (s.transactions || []).length + '\n' +
    '• Dompet: ' + (s.wallets || []).length + '\n' +
    '• Pos Kantong: ' + (s.envelopes || []).length + '\n' +
    '• Tagihan Rutin: ' + (s.recurringBills || []).length + '\n' +
    '• Utang / Piutang: ' + (s.debts || []).length + '\n' +
    '• Rekap Bulanan: ' + (s.monthlyClosings || []).length + '\n' +
    '• Wishlist Tunda Beli: ' + (s.wishlist || []).length,
    ui.ButtonSet.OK
  );
}

// ============================================================================
// ENDPOINT WEB APP (GET & POST)
// ============================================================================
function doGet() {
  return jsonResponse({
    ok: true,
    app: 'HematKu Pro Sync Endpoint',
    message: 'Endpoint aktif. Gunakan HTTP POST dengan token valid dari aplikasi HematKu Pro.',
    serverTime: new Date().toISOString()
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: 'Body request kosong.' });
    }

    const payload = JSON.parse(e.postData.contents);
    const token = String(payload.token || '');

    if (!token || token !== SECRET_TOKEN) {
      return jsonResponse({
        ok: false,
        error: 'Token rahasia salah! Periksa kembali Secret Token Anda.'
      });
    }

    const action = payload.action;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const isDefaultToken = SECRET_TOKEN === 'GANTI_TOKEN_RAHASIA_HEMATKU_2026';

    if (action === 'ping') {
      const meta = readCloudState(ss);
      return jsonResponse({
        ok: true,
        action: 'ping',
        sheetName: ss.getName(),
        hasCloudState: Boolean(meta.state),
        cloudUpdatedAt: meta.updatedAt || 0,
        warning: isDefaultToken ? 'Anda masih memakai token default. Sebaiknya ganti SECRET_TOKEN di Apps Script!' : '',
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'pull') {
      const meta = readCloudState(ss);
      if (!meta.state) {
        return jsonResponse({
          ok: true,
          action: 'pull',
          empty: true,
          message: 'Belum ada data tersimpan di Google Sheets.',
          cloudUpdatedAt: 0
        });
      }
      return jsonResponse({
        ok: true,
        action: 'pull',
        empty: false,
        state: meta.state,
        cloudUpdatedAt: meta.updatedAt || 0,
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'push') {
      lock.waitLock(15000);
      const incomingState = payload.state;
      if (!incomingState || !Array.isArray(incomingState.transactions) || !Array.isArray(incomingState.envelopes)) {
        return jsonResponse({ ok: false, error: 'Format state tidak valid.' });
      }

      const existing = readCloudState(ss);
      const baseUpdatedAt = Number(payload.baseUpdatedAt || 0);
      const force = Boolean(payload.force);

      // Cek konflik agar perangkat lama tidak menimpa data yang lebih baru di Cloud secara tidak sengaja
      if (!force && existing.updatedAt && existing.updatedAt > baseUpdatedAt && existing.updatedAt !== incomingState.updatedAt) {
        return jsonResponse({
          ok: false,
          conflict: true,
          cloudUpdatedAt: existing.updatedAt,
          error: 'Data di Google Sheets lebih baru dari perangkat ini. Tarik (Pull) data terlebih dahulu atau pilih Paksa Kirim.'
        });
      }

      const nowMs = Number(incomingState.updatedAt) || Date.now();
      incomingState.updatedAt = nowMs;

      writeCloudState(ss, incomingState, nowMs);
      writeReadableSheets(ss, incomingState, nowMs, false);

      return jsonResponse({
        ok: true,
        action: 'push',
        updatedAt: nowMs,
        warning: isDefaultToken ? 'Jangan lupa ganti SECRET_TOKEN default di Apps Script!' : '',
        counts: {
          transactions: incomingState.transactions.length,
          envelopes: incomingState.envelopes.length,
          transfers: (incomingState.transfers || []).length,
          wishlist: (incomingState.wishlist || []).length
        },
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'format_template') {
      lock.waitLock(25000);
      let targetState = payload.state;
      if (!targetState || !Array.isArray(targetState.transactions)) {
        const existing = readCloudState(ss);
        targetState = existing.state;
      }
      if (!targetState || !Array.isArray(targetState.transactions)) {
        return jsonResponse({ ok: false, error: 'Belum ada data untuk dirapikan ke template sheet.' });
      }

      const nowMs = Number(targetState.updatedAt) || Date.now();
      targetState.updatedAt = nowMs;

      writeCloudState(ss, targetState, nowMs);
      const formattedCount = writeReadableSheets(ss, targetState, nowMs, true);

      return jsonResponse({
        ok: true,
        action: 'format_template',
        updatedAt: nowMs,
        formattedSheets: formattedCount,
        sheetName: ss.getName(),
        serverTime: new Date().toISOString()
      });
    }

    return jsonResponse({ ok: false, error: 'Action tidak dikenal: ' + action });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: 'Error server Apps Script: ' + (err && err.message ? err.message : String(err))
    });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// ============================================================================
// PENYIMPANAN STATE TEKNIS (_AppState)
// ============================================================================
function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function readCloudState(ss) {
  const sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return { state: null, updatedAt: 0 };
  }

  const lastRow = sheet.getLastRow();
  const updatedAt = Number(sheet.getRange(2, 2).getValue()) || 0;
  const chunkValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const jsonStr = chunkValues.map((row) => String(row[0] || '')).join('');

  if (!jsonStr) {
    return { state: null, updatedAt: 0 };
  }

  try {
    return { state: JSON.parse(jsonStr), updatedAt: updatedAt };
  } catch (_) {
    return { state: null, updatedAt: 0 };
  }
}

function writeCloudState(ss, state, updatedAt) {
  const sheet = getOrCreateSheet(ss, STATE_SHEET_NAME);
  const jsonStr = JSON.stringify(state);
  const chunks = [];

  for (let i = 0; i < jsonStr.length; i += CHUNK_SIZE) {
    chunks.push([jsonStr.slice(i, i + CHUNK_SIZE)]);
  }
  if (chunks.length === 0) chunks.push(['{}']);

  sheet.clear();
  sheet.getRange(1, 1, 1, 3).setValues([['JSON_CHUNK', 'UPDATED_AT_MS', 'LAST_SYNC_WIB']])
    .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');

  sheet.getRange(2, 1, chunks.length, 1).setValues(chunks);
  sheet.getRange(2, 2).setValue(updatedAt);
  sheet.getRange(2, 3).setValue(Utilities.formatDate(new Date(updatedAt), TIMEZONE, 'yyyy-MM-dd HH:mm:ss'));

  if (!sheet.isSheetHidden()) {
    try { sheet.hideSheet(); } catch (_) {}
  }
}

// Helper sanitasi agar tidak pernah ada undefined/NaN/null masuk ke setValues
function cleanText(val, fallback) {
  if (val === undefined || val === null) return fallback || '';
  return String(val);
}

function cleanNum(val) {
  const n = Number(val);
  return isFinite(n) ? n : 0;
}

// ============================================================================
// PEMBANGUN 10 SHEET TEMPLATE & DASHBOARD
// ============================================================================
function writeReadableSheets(ss, state, updatedAt, fullTemplate) {
  const isFull = Boolean(fullTemplate);
  const envelopes = Array.isArray(state.envelopes) ? state.envelopes : [];
  const transactions = Array.isArray(state.transactions) ? state.transactions : [];
  const transfers = Array.isArray(state.transfers) ? state.transfers : [];
  const wallets = Array.isArray(state.wallets) ? state.wallets : [];
  const walletTransfers = Array.isArray(state.walletTransfers) ? state.walletTransfers : [];
  const debts = Array.isArray(state.debts) ? state.debts : [];
  const recurringBills = Array.isArray(state.recurringBills) ? state.recurringBills : [];
  const monthlyClosings = Array.isArray(state.monthlyClosings) ? state.monthlyClosings : [];
  const wishlist = Array.isArray(state.wishlist) ? state.wishlist : [];
  const limits = state.limits || { daily: 100000, monthly: 3000000 };

  // Peta Pos Kantong & saldo masing-masing
  const envMap = {};
  const balMap = {};
  envelopes.forEach((e) => {
    envMap[e.id] = e.name;
    balMap[e.id] = { allocated: 0, spent: 0, remaining: 0 };
  });

  // Peta Dompet (Cash vs Saldo Digital) & saldo masing-masing
  const walletMap = {};
  const walletTypeMap = {};
  const walletBalMap = {};
  wallets.forEach((w) => {
    walletMap[w.id] = w.name;
    walletTypeMap[w.id] = w.type || 'cash';
    walletBalMap[w.id] = { income: 0, expense: 0, netTransfer: 0, balance: 0 };
  });
  const defaultWalletId = wallets.length ? wallets[0].id : '';

  let totalIncome = 0;
  let totalExpense = 0;
  const monthlyAgg = {};
  const categoryAgg = {};

  transactions.forEach((tx) => {
    const amt = cleanNum(tx.amount);
    const wid = (tx.walletId && walletBalMap[tx.walletId]) ? tx.walletId : defaultWalletId;
    const ym = cleanText(tx.date).slice(0, 7);

    if (ym && /^\d{4}-\d{2}$/.test(ym)) {
      if (!monthlyAgg[ym]) monthlyAgg[ym] = { income: 0, expense: 0 };
      if (tx.type === 'income') monthlyAgg[ym].income += amt;
      else monthlyAgg[ym].expense += amt;
    }

    if (tx.type === 'income') {
      totalIncome += amt;
      if (wid && walletBalMap[wid]) walletBalMap[wid].income += amt;
      if (tx.splits) {
        Object.keys(tx.splits).forEach((envId) => {
          if (balMap[envId]) balMap[envId].allocated += cleanNum(tx.splits[envId]);
        });
      }
    } else {
      totalExpense += amt;
      const catName = cleanText(tx.category, 'Lainnya');
      categoryAgg[catName] = (categoryAgg[catName] || 0) + amt;
      if (wid && walletBalMap[wid]) walletBalMap[wid].expense += amt;
      if (tx.envelopeId && balMap[tx.envelopeId]) {
        balMap[tx.envelopeId].spent += amt;
      }
    }
  });

  transfers.forEach((tr) => {
    const amt = cleanNum(tr.amount);
    if (balMap[tr.fromId]) balMap[tr.fromId].allocated -= amt;
    if (balMap[tr.toId]) balMap[tr.toId].allocated += amt;
  });

  walletTransfers.forEach((wt) => {
    const amt = cleanNum(wt.amount);
    if (walletBalMap[wt.fromWalletId]) walletBalMap[wt.fromWalletId].netTransfer -= amt;
    if (walletBalMap[wt.toWalletId]) walletBalMap[wt.toWalletId].netTransfer += amt;
  });

  Object.keys(balMap).forEach((id) => {
    balMap[id].remaining = balMap[id].allocated - balMap[id].spent;
  });

  let totalDigital = 0;
  let totalCash = 0;
  Object.keys(walletBalMap).forEach((id) => {
    const wb = walletBalMap[id];
    wb.balance = wb.income - wb.expense + wb.netTransfer;
    if (walletTypeMap[id] === 'cash') totalCash += wb.balance;
    else totalDigital += wb.balance;
  });

  const openReceivable = debts
    .filter((d) => d.kind === 'receivable' && d.status !== 'paid')
    .reduce((s, d) => s + Math.max(0, Number(d.amount || 0) - Number(d.paidAmount || 0)), 0);
  const openPayable = debts
    .filter((d) => d.kind === 'payable' && d.status !== 'paid')
    .reduce((s, d) => s + Math.max(0, Number(d.amount || 0) - Number(d.paidAmount || 0)), 0);

  const currentMonthStr = Utilities.formatDate(new Date(updatedAt), TIMEZONE, 'yyyy-MM');
  const unpaidBillsTotal = recurringBills
    .filter((b) => !(b.paidMonths && b.paidMonths[currentMonthStr]))
    .reduce((s, b) => s + Number(b.amount || 0), 0);

  const netBalance = totalIncome - totalExpense;
  const saveRatio = totalIncome > 0 ? Math.max(0, netBalance / totalIncome) : 0;
  const formattedSyncTime = Utilities.formatDate(new Date(updatedAt), TIMEZONE, 'yyyy-MM-dd HH:mm:ss') + ' WIB';

  // 1. Sheet Ringkasan (Dashboard Eksekutif + KPI + Grafik)
  const sSummary = getOrCreateSheet(ss, 'Ringkasan');
  writeExecutiveSummarySheet(sSummary, {
    netBalance: netBalance,
    totalDigital: totalDigital,
    totalCash: totalCash,
    totalIncome: totalIncome,
    totalExpense: totalExpense,
    saveRatio: saveRatio,
    openReceivable: openReceivable,
    openPayable: openPayable,
    unpaidBillsTotal: unpaidBillsTotal,
    savedFromCancel: Number(state.savedFromCancel || 0),
    limits: limits,
    txCount: transactions.length,
    currentMonthStr: currentMonthStr,
    formattedSyncTime: formattedSyncTime,
    monthlyAgg: monthlyAgg,
    categoryAgg: categoryAgg,
    isFull: isFull
  });

  // 2. Sheet Transaksi (diurutkan tanggal terbaru di atas)
  const sTx = getOrCreateSheet(ss, 'Transaksi');
  const sortedTx = transactions.slice().sort((a, b) => {
    const d = String(b.date || '').localeCompare(String(a.date || ''));
    if (d !== 0) return d;
    return String(b.id || '').localeCompare(String(a.id || ''));
  });
  const txRows = [['Tanggal', 'Tipe', 'Kategori', 'Sifat', 'Tipe Dana', 'Dompet', 'Pos Kantong', 'Catatan', 'Nominal', 'ID']];
  sortedTx.forEach((t) => {
    let envLabel = 'Terbagi Otomatis';
    if (t.type === 'expense') {
      envLabel = envMap[t.envelopeId] || '-';
    } else if (t.splits) {
      const nonZero = Object.keys(t.splits).filter((k) => Number(t.splits[k]) > 0);
      if (nonZero.length === 1) {
        envLabel = envMap[nonZero[0]] || '1 Pos';
      }
    }
    const wid = (t.walletId && walletMap[t.walletId]) ? t.walletId : defaultWalletId;
    const danaLabel = walletTypeMap[wid] === 'cash' ? 'Cash (Tunai)' : 'Saldo Digital';
    txRows.push([
      t.date || '',
      t.type === 'income' ? 'Pemasukan' : 'Pengeluaran',
      t.category || '',
      t.type === 'income' ? '-' : (t.priority === 'want' ? 'Keinginan' : 'Kebutuhan Pokok'),
      danaLabel,
      walletMap[wid] || '-',
      envLabel,
      t.note || '',
      Number(t.amount || 0),
      String(t.id || '')
    ]);
  });
  writeStyledTable(sTx, txRows, {
    headerColor: '#059669',
    tabColor: '#2563eb',
    currencyCols: [9],
    centerCols: [1, 2, 4, 5],
    idCol: 10,
    dateCols: [1],
    txSummaryFooter: { typeCol: 2, amountCol: 9 },
    enableFilter: isFull,
    statusRules: [
      { col: 2, text: 'Pemasukan', bg: '#dcfce7', fg: '#166534' },
      { col: 2, text: 'Pengeluaran', bg: '#ffe4e6', fg: '#9f1239' },
      { col: 4, text: 'Keinginan', bg: '#fef3c7', fg: '#92400e' },
      { col: 4, text: 'Kebutuhan Pokok', bg: '#f0fdf4', fg: '#166534' },
      { col: 5, text: 'Cash (Tunai)', bg: '#fef3c7', fg: '#92400e' },
      { col: 5, text: 'Saldo Digital', bg: '#dbeafe', fg: '#1e40af' }
    ]
  });

  // 3. Sheet Dompet
  const sWal = getOrCreateSheet(ss, 'Dompet');
  const walRows = [['Nama Dompet', 'Kelompok', 'Jenis', 'Total Masuk', 'Total Keluar', 'Transfer Bersih', 'Saldo Akhir', 'ID']];
  wallets.forEach((w) => {
    const wb = walletBalMap[w.id] || { income: 0, expense: 0, netTransfer: 0, balance: 0 };
    const isCash = w.type === 'cash';
    const typeLbl = w.type === 'bank' ? 'Rekening Bank' : (w.type === 'ewallet' ? 'E-Wallet / QRIS' : 'Tunai / Cash');
    walRows.push([
      w.name || '',
      isCash ? 'Cash (Tunai)' : 'Saldo Digital',
      typeLbl,
      wb.income,
      wb.expense,
      wb.netTransfer,
      wb.balance,
      String(w.id || '')
    ]);
  });
  writeStyledTable(sWal, walRows, {
    headerColor: '#7c3aed',
    tabColor: '#7c3aed',
    currencyCols: [4, 5, 6, 7],
    sumCols: [4, 5, 6, 7],
    centerCols: [2, 3],
    idCol: 8,
    negativeCols: [7],
    enableFilter: isFull,
    statusRules: [
      { col: 2, text: 'Cash (Tunai)', bg: '#fef3c7', fg: '#92400e' },
      { col: 2, text: 'Saldo Digital', bg: '#dbeafe', fg: '#1e40af' }
    ]
  });

  // 4. Sheet Pos_Kantong
  const sEnv = getOrCreateSheet(ss, 'Pos_Kantong');
  const envRows = [['Nama Pos', 'Persentase (%)', 'Aturan Akhir Bulan', 'Total Masuk', 'Total Terpakai', 'Sisa Saldo', 'Target Tabungan', 'ID']];
  envelopes.forEach((e) => {
    const b = balMap[e.id] || { allocated: 0, spent: 0, remaining: 0 };
    const policyLabel = (e.rolloverPolicy === 'sweep' && e.sweepTargetId && envMap[e.sweepTargetId])
      ? ('Pindah Sisa ke ' + envMap[e.sweepTargetId])
      : 'Akumulasi Bulan Depan';
    envRows.push([
      e.name || '',
      Number(e.percent || 0),
      policyLabel,
      b.allocated,
      b.spent,
      b.remaining,
      Number(e.target || 0),
      String(e.id || '')
    ]);
  });
  writeStyledTable(sEnv, envRows, {
    headerColor: '#0d9488',
    tabColor: '#0d9488',
    currencyCols: [4, 5, 6, 7],
    percentIntCols: [2],
    sumCols: [2, 4, 5, 6, 7],
    centerCols: [2],
    idCol: 8,
    negativeCols: [6],
    enableFilter: isFull
  });

  // 5. Sheet Tagihan_Rutin
  const sBill = getOrCreateSheet(ss, 'Tagihan_Rutin');
  const billRows = [['Nama Tagihan', 'Tgl Jatuh Tempo', 'Kategori', 'Dompet Default', 'Pos Default', 'Nominal', 'Status (' + currentMonthStr + ')', 'ID']];
  recurringBills.slice().sort((a, b) => Number(a.dueDay || 1) - Number(b.dueDay || 1)).forEach((b) => {
    const isPaid = Boolean(b.paidMonths && b.paidMonths[currentMonthStr]);
    billRows.push([
      b.name || '',
      'Tanggal ' + Number(b.dueDay || 1),
      b.category || 'Tagihan',
      walletMap[b.walletId] || '-',
      envMap[b.envelopeId] || '-',
      Number(b.amount || 0),
      isPaid ? 'Lunas' : 'Belum Dibayar',
      String(b.id || '')
    ]);
  });
  writeStyledTable(sBill, billRows, {
    headerColor: '#ea580c',
    tabColor: '#ea580c',
    currencyCols: [6],
    sumCols: [6],
    centerCols: [2, 7],
    idCol: 8,
    enableFilter: isFull,
    statusRules: [
      { col: 7, text: 'Lunas', bg: '#dcfce7', fg: '#166534' },
      { col: 7, text: 'Belum Dibayar', bg: '#ffedd5', fg: '#9a3412' }
    ]
  });

  // 6. Sheet Utang_Piutang
  const sDebt = getOrCreateSheet(ss, 'Utang_Piutang');
  const debtRows = [['Tipe', 'Nama Orang', 'Nominal', 'Sudah Dibayar', 'Sisa', 'Status', 'Tanggal', 'Jatuh Tempo', 'Catatan', 'ID']];
  debts.forEach((d) => {
    const amt = Number(d.amount || 0);
    const paid = Number(d.paidAmount || 0);
    debtRows.push([
      d.kind === 'receivable' ? 'Piutang' : 'Utang',
      d.person || '',
      amt,
      paid,
      Math.max(0, amt - paid),
      d.status === 'paid' ? 'Lunas' : 'Belum Lunas',
      d.date || '',
      d.dueDate || '-',
      d.note || '',
      String(d.id || '')
    ]);
  });
  writeStyledTable(sDebt, debtRows, {
    headerColor: '#e11d48',
    tabColor: '#e11d48',
    currencyCols: [3, 4, 5],
    sumCols: [3, 4, 5],
    centerCols: [1, 6, 7, 8],
    dateCols: [7],
    idCol: 10,
    enableFilter: isFull,
    statusRules: [
      { col: 1, text: 'Piutang', bg: '#dbeafe', fg: '#1e40af' },
      { col: 1, text: 'Utang', bg: '#ffe4e6', fg: '#9f1239' },
      { col: 6, text: 'Lunas', bg: '#dcfce7', fg: '#166534' },
      { col: 6, text: 'Belum Lunas', bg: '#ffe4e6', fg: '#9f1239' }
    ]
  });

  // 7. Sheet Transfer_Pos
  const sTr = getOrCreateSheet(ss, 'Transfer_Pos');
  const trRows = [['Tanggal', 'Dari Pos', 'Ke Pos', 'Catatan', 'Nominal', 'ID']];
  transfers.slice().reverse().forEach((tr) => {
    trRows.push([
      tr.date || '',
      envMap[tr.fromId] || tr.fromId || '-',
      envMap[tr.toId] || tr.toId || '-',
      tr.note || (tr.isAutoSweep ? 'Tutup Bulan Otomatis' : 'Pindah Saldo Manual'),
      Number(tr.amount || 0),
      String(tr.id || '')
    ]);
  });
  writeStyledTable(sTr, trRows, {
    headerColor: '#475569',
    tabColor: '#475569',
    currencyCols: [5],
    sumCols: [5],
    centerCols: [1],
    dateCols: [1],
    idCol: 6,
    enableFilter: isFull
  });

  // 8. Sheet Transfer_Dompet
  const sWt = getOrCreateSheet(ss, 'Transfer_Dompet');
  const wtRows = [['Tanggal', 'Dari Dompet', 'Ke Dompet', 'Catatan', 'Nominal', 'Biaya Admin', 'ID']];
  walletTransfers.slice().reverse().forEach((wt) => {
    wtRows.push([
      wt.date || '',
      walletMap[wt.fromWalletId] || wt.fromWalletId || '-',
      walletMap[wt.toWalletId] || wt.toWalletId || '-',
      wt.note || 'Transfer antar dompet',
      Number(wt.amount || 0),
      Number(wt.adminFee || 0),
      String(wt.id || '')
    ]);
  });
  writeStyledTable(sWt, wtRows, {
    headerColor: '#334155',
    tabColor: '#334155',
    currencyCols: [5, 6],
    sumCols: [5, 6],
    centerCols: [1],
    dateCols: [1],
    idCol: 7,
    enableFilter: isFull
  });

  // 9. Sheet Rekap_Bulanan
  const sCls = getOrCreateSheet(ss, 'Rekap_Bulanan');
  const clsRows = [['Bulan', 'Total Masuk', 'Total Keluar', 'Sisa Pindah ke Tabungan', 'Akumulasi Bulan Depan', 'Ditutup Pada', 'ID']];
  monthlyClosings.slice().sort((a, b) => String(b.month || '').localeCompare(String(a.month || ''))).forEach((c) => {
    const dt = c.closedAt ? Utilities.formatDate(new Date(c.closedAt), TIMEZONE, 'yyyy-MM-dd HH:mm') : '';
    clsRows.push([
      c.month || '',
      Number(c.monthIncome || 0),
      Number(c.monthExpense || 0),
      Number(c.totalSweep || 0),
      Number(c.totalCarry || 0),
      dt,
      String(c.id || '')
    ]);
  });
  writeStyledTable(sCls, clsRows, {
    headerColor: '#4f46e5',
    tabColor: '#4f46e5',
    currencyCols: [2, 3, 4, 5],
    sumCols: [2, 3, 4, 5],
    centerCols: [1, 6],
    idCol: 7,
    enableFilter: isFull
  });

  // 10. Sheet Wishlist
  const sWish = getOrCreateSheet(ss, 'Wishlist');
  const wishRows = [['Nama Barang', 'Perkiraan Harga', 'Ditambahkan Pada', 'ID']];
  wishlist.forEach((w) => {
    const dt = w.createdAt ? Utilities.formatDate(new Date(w.createdAt), TIMEZONE, 'yyyy-MM-dd HH:mm') : '';
    wishRows.push([
      w.name || '',
      Number(w.price || 0),
      dt,
      String(w.id || '')
    ]);
  });
  writeStyledTable(sWish, wishRows, {
    headerColor: '#d97706',
    tabColor: '#d97706',
    currencyCols: [2],
    sumCols: [2],
    centerCols: [3],
    idCol: 4,
    enableFilter: isFull
  });

  // Rapikan urutan tab & hapus Sheet1 kosong bawaan saat mode template penuh
  if (isFull) {
    ORDERED_SHEET_NAMES.forEach((name, idx) => {
      try {
        const sh = ss.getSheetByName(name);
        if (sh) {
          ss.setActiveSheet(sh);
          ss.moveActiveSheet(idx + 1);
        }
      } catch (_) {}
    });

    try {
      const defSheet = ss.getSheetByName('Sheet1');
      if (defSheet && ss.getSheets().length > 1 && defSheet.getLastRow() <= 1 && defSheet.getLastColumn() <= 1) {
        const v = String(defSheet.getRange(1, 1).getValue() || '').trim();
        if (!v) ss.deleteSheet(defSheet);
      }
    } catch (_) {}

    try { ss.setActiveSheet(sSummary); } catch (_) {}
  }

  return ORDERED_SHEET_NAMES.length;
}

function getFormulaSep(ss) {
  try {
    const loc = String((ss && ss.getSpreadsheetLocale()) || '').toLowerCase();
    // Locale yang memakai titik koma (;) sebagai pemisah argumen rumus Google Sheets
    const semiPrefixes = [
      'id', 'in', 'de', 'fr', 'es', 'it', 'pt', 'nl', 'ru', 'pl', 'tr', 'vi',
      'cs', 'sk', 'hu', 'ro', 'bg', 'hr', 'sr', 'sl', 'da', 'fi', 'no', 'nb',
      'sv', 'uk', 'el', 'ar', 'ca', 'et', 'lv', 'lt'
    ];
    const prefix = loc.split('_')[0].split('-')[0];
    if (semiPrefixes.indexOf(prefix) !== -1) return ';';
  } catch (_) {}
  return ',';
}

// ============================================================================
// DASHBOARD SHEET "Ringkasan" (KPI CARDS + TABEL + 3 GRAFIK OTOMATIS)
// ============================================================================
function writeExecutiveSummarySheet(sheet, ctx) {
  safeClearSheet(sheet);
  const sep = getFormulaSep(sheet.getParent());
  try {
    sheet.getCharts().forEach((c) => sheet.removeChart(c));
  } catch (_) {}
  try { sheet.setTabColor('#059669'); } catch (_) {}
  try { sheet.setHiddenGridlines(true); } catch (_) {}

  // Banner Judul Utama (A1:H2)
  sheet.getRange('A1:H1').merge()
    .setValue('HEMATKU PRO — DASHBOARD & LAPORAN KEUANGAN PRIBADI')
    .setFontFamily('Arial').setFontSize(14).setFontWeight('bold')
    .setBackground('#064e3b').setFontColor('#ffffff')
    .setVerticalAlignment('middle').setHorizontalAlignment('left');
  sheet.setRowHeight(1, 42);

  sheet.getRange('A2:H2').merge()
    .setValue('Terakhir disinkronkan: ' + ctx.formattedSyncTime + '   •   Periode Aktif: ' + ctx.currentMonthStr + '   •   Gunakan menu "HematKu Pro" untuk merapikan ulang kapan saja')
    .setFontFamily('Arial').setFontSize(9).setFontStyle('italic')
    .setBackground('#ecfdf5').setFontColor('#065f46')
    .setVerticalAlignment('middle').setHorizontalAlignment('left');
  sheet.setRowHeight(2, 24);
  sheet.setRowHeight(3, 14);

  // 4 KARTU KPI UTAMA (Baris 4–5) — memakai rumus dinamis agar selalu akurat!
  const kpiCards = [
    { col: 1, title: 'TOTAL SALDO BERSIH', formula: '=B10', fmt: '"Rp "#,##0', bg: '#d1fae5', fg: '#065f46', valFg: '#064e3b', border: '#10b981' },
    { col: 3, title: 'SALDO DIGITAL (BANK/E-WALLET)', formula: '=F8', fmt: '"Rp "#,##0', bg: '#dbeafe', fg: '#1e40af', valFg: '#1e3a8a', border: '#3b82f6' },
    { col: 5, title: 'UANG CASH (TUNAI)', formula: '=F9', fmt: '"Rp "#,##0', bg: '#fef3c7', fg: '#92400e', valFg: '#78350f', border: '#f59e0b' },
    { col: 7, title: 'RASIO HEMAT KESELURUHAN', formula: '=IF(B8>0' + sep + 'MAX(0' + sep + '(B8-B9)/B8)' + sep + '0)', fmt: '0.0%', bg: '#e0e7ff', fg: '#3730a3', valFg: '#312e81', border: '#6366f1' }
  ];

  sheet.setRowHeight(4, 32);
  sheet.setRowHeight(5, 44);
  kpiCards.forEach((card) => {
    const titleRng = sheet.getRange(4, card.col, 1, 2).merge();
    titleRng.setValue(card.title)
      .setFontFamily('Arial').setFontSize(8.5).setFontWeight('bold')
      .setBackground(card.bg).setFontColor(card.fg)
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setWrap(true);

    const valRng = sheet.getRange(5, card.col, 1, 2).merge();
    valRng.setFormula(card.formula)
      .setNumberFormat(card.fmt)
      .setFontFamily('Arial').setFontSize(14).setFontWeight('bold')
      .setBackground(card.bg).setFontColor(card.valFg)
      .setHorizontalAlignment('center').setVerticalAlignment('middle');

    sheet.getRange(4, card.col, 2, 2).setBorder(true, true, true, true, false, false, card.border, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  sheet.setRowHeight(6, 16);

  // BAGIAN 1: Posisi Keuangan Detail (A7:C18)
  const posHeaderRow = 7;
  sheet.getRange(posHeaderRow, 1, 1, 3).setValues([['POSISI KEUANGAN DETAIL', 'NILAI', 'KETERANGAN']])
    .setFontFamily('Arial').setFontSize(9).setFontWeight('bold')
    .setBackground('#059669').setFontColor('#ffffff').setVerticalAlignment('middle');
  sheet.getRange(posHeaderRow, 2).setHorizontalAlignment('right');
  sheet.setRowHeight(posHeaderRow, 28);

  const posStart = posHeaderRow + 1;
  const posRows = [
    ['Total Pemasukan', ctx.totalIncome, '"Rp "#,##0', 'Seluruh pemasukan tercatat'],
    ['Total Pengeluaran', ctx.totalExpense, '"Rp "#,##0', 'Seluruh pengeluaran tercatat'],
    ['Arus Kas Bersih (Masuk - Keluar)', '', '"Rp "#,##0', 'Selisih kumulatif bersih', '=B' + posStart + '-B' + (posStart + 1)],
    ['Piutang Belum Lunas', ctx.openReceivable, '"Rp "#,##0', 'Uang Anda di orang lain'],
    ['Utang Belum Lunas', ctx.openPayable, '"Rp "#,##0', 'Kewajiban yang harus dibayar'],
    ['Kekayaan Bersih (+Piutang -Utang)', '', '"Rp "#,##0', 'Estimasi posisi bersih akhir', '=B' + (posStart + 2) + '+B' + (posStart + 3) + '-B' + (posStart + 4)],
    ['Tagihan Rutin Belum Bayar', ctx.unpaidBillsTotal, '"Rp "#,##0', 'Bulan ' + ctx.currentMonthStr],
    ['Uang Diselamatkan (Anti-Boros)', ctx.savedFromCancel, '"Rp "#,##0', 'Dari Rem 5 Detik & Tunda 24 Jam'],
    ['Batas Pengeluaran Harian', Number(ctx.limits.daily || 0), '"Rp "#,##0', 'Target maksimal harian'],
    ['Batas Pengeluaran Bulanan', Number(ctx.limits.monthly || 0), '"Rp "#,##0', 'Target maksimal bulanan'],
    ['Jumlah Transaksi Tercatat', ctx.txCount, '#,##0', 'Total baris di sheet Transaksi']
  ];

  const posValues = posRows.map((r) => [r[0], r[1], r[3]]);
  sheet.getRange(posStart, 1, posValues.length, 3).setValues(posValues)
    .setFontFamily('Arial').setFontSize(9).setVerticalAlignment('middle');
  const posBgs = posRows.map((_, i) => {
    if (i === 2 || i === 5) return ['#ecfdf5', '#ecfdf5', '#ecfdf5'];
    return i % 2 === 1 ? ['#f8fafc', '#f8fafc', '#f8fafc'] : ['#ffffff', '#ffffff', '#ffffff'];
  });
  sheet.getRange(posStart, 1, posValues.length, 3).setBackgrounds(posBgs);
  sheet.getRange(posStart, 2, posValues.length, 1).setHorizontalAlignment('right');
  sheet.getRange(posStart, 1, posValues.length, 3).setWrap(true);
  sheet.setRowHeights(posStart, posValues.length, 26);
  posRows.forEach((r, idx) => {
    if (r[4]) sheet.getRange(posStart + idx, 2).setFormula(r[4]);
    sheet.getRange(posStart + idx, 2).setNumberFormat(r[2]);
    if (idx === 2 || idx === 5) {
      sheet.getRange(posStart + idx, 1, 1, 2).setFontWeight('bold');
    }
  });
  sheet.getRange(posHeaderRow, 1, posValues.length + 1, 3)
    .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // BAGIAN 2: Komposisi Saldo Digital vs Cash (di E7:G10 — data sumber chart!)
  const splitHeaderRow = 7;
  sheet.getRange(splitHeaderRow, 5, 1, 3).setValues([['JENIS DANA', 'SALDO', 'PORSI (%)']])
    .setFontFamily('Arial').setFontSize(9).setFontWeight('bold')
    .setBackground('#1e293b').setFontColor('#ffffff').setVerticalAlignment('middle');
  sheet.getRange(splitHeaderRow, 6, 1, 2).setHorizontalAlignment('right');
  const posSumBase = Math.max(0, ctx.totalDigital) + Math.max(0, ctx.totalCash);
  const splitRows = [
    ['Saldo Digital (Bank/E-Wallet)', ctx.totalDigital, ''],
    ['Cash (Uang Tunai)', ctx.totalCash, '']
  ];
  sheet.getRange(splitHeaderRow + 1, 5, 2, 3).setValues(splitRows)
    .setFontFamily('Arial').setFontSize(9).setVerticalAlignment('middle')
    .setBackgrounds([['#eff6ff', '#eff6ff', '#eff6ff'], ['#fffbeb', '#fffbeb', '#fffbeb']]);
  sheet.getRange(splitHeaderRow + 1, 7).setFormula('=IF((MAX(0' + sep + 'F8)+MAX(0' + sep + 'F9))>0' + sep + 'MAX(0' + sep + 'F8)/(MAX(0' + sep + 'F8)+MAX(0' + sep + 'F9))' + sep + '0)');
  sheet.getRange(splitHeaderRow + 2, 7).setFormula('=IF((MAX(0' + sep + 'F8)+MAX(0' + sep + 'F9))>0' + sep + 'MAX(0' + sep + 'F9)/(MAX(0' + sep + 'F8)+MAX(0' + sep + 'F9))' + sep + '0)');
  sheet.getRange(splitHeaderRow + 1, 6, 2, 1).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
  sheet.getRange(splitHeaderRow + 1, 7, 2, 1).setNumberFormat('0.0%').setHorizontalAlignment('right');
  sheet.getRange(splitHeaderRow + 3, 5).setValue('TOTAL DANA');
  sheet.getRange(splitHeaderRow + 3, 6).setFormula('=SUM(F8:F9)');
  sheet.getRange(splitHeaderRow + 3, 7).setFormula('=SUM(G8:G9)');
  sheet.getRange(splitHeaderRow + 3, 5, 1, 3)
    .setFontFamily('Arial').setFontSize(9).setFontWeight('bold').setBackground('#e2e8f0').setVerticalAlignment('middle');
  sheet.getRange(splitHeaderRow + 3, 6).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
  sheet.getRange(splitHeaderRow + 3, 7).setNumberFormat('0.0%').setHorizontalAlignment('right');
  sheet.getRange(splitHeaderRow, 5, 4, 3).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // BAGIAN 3: Distribusi Pengeluaran per Kategori (di E12:G...)
  const catHeaderRow = 12;
  sheet.getRange(catHeaderRow, 5, 1, 3).setValues([['KATEGORI PENGELUARAN', 'TOTAL', 'PORSI (%)']])
    .setFontFamily('Arial').setFontSize(9).setFontWeight('bold')
    .setBackground('#0f766e').setFontColor('#ffffff').setVerticalAlignment('middle');
  sheet.getRange(catHeaderRow, 6, 1, 2).setHorizontalAlignment('right');
  sheet.setRowHeight(catHeaderRow, 28);

  const cats = Object.keys(ctx.categoryAgg)
    .map((k) => [k, ctx.categoryAgg[k]])
    .sort((a, b) => b[1] - a[1]);

  let catEndRow = catHeaderRow + 1;
  if (cats.length > 0) {
    const cStart = catHeaderRow + 1;
    const cRows = cats.map((c) => [c[0], c[1], ctx.totalExpense > 0 ? c[1] / ctx.totalExpense : 0]);
    const cBgs = cRows.map((_, i) => i % 2 === 1 ? ['#f8fafc', '#f8fafc', '#f8fafc'] : ['#ffffff', '#ffffff', '#ffffff']);
    sheet.getRange(cStart, 5, cRows.length, 3).setValues(cRows)
      .setFontFamily('Arial').setFontSize(9).setVerticalAlignment('middle').setBackgrounds(cBgs);
    sheet.getRange(cStart, 6, cRows.length, 1).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
    sheet.getRange(cStart, 7, cRows.length, 1).setNumberFormat('0.0%').setHorizontalAlignment('right');
    sheet.setRowHeights(cStart, cRows.length, 24);
    catEndRow = cStart + cRows.length - 1;
    const cTotalRow = catEndRow + 1;
    sheet.getRange(cTotalRow, 5).setValue('TOTAL PENGELUARAN');
    sheet.getRange(cTotalRow, 6).setFormula('=SUM(F' + cStart + ':F' + catEndRow + ')');
    sheet.getRange(cTotalRow, 7).setFormula('=SUM(G' + cStart + ':G' + catEndRow + ')');
    sheet.getRange(cTotalRow, 5, 1, 3)
      .setFontFamily('Arial').setFontSize(9).setFontWeight('bold').setBackground('#e2e8f0').setVerticalAlignment('middle');
    sheet.getRange(cTotalRow, 6).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
    sheet.getRange(cTotalRow, 7).setNumberFormat('0.0%').setHorizontalAlignment('right');
    sheet.getRange(catHeaderRow, 5, cRows.length + 2, 3).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  } else {
    sheet.getRange(catHeaderRow + 1, 5, 1, 3).merge().setValue('Belum ada data pengeluaran.').setFontStyle('italic').setFontColor('#64748b');
    sheet.getRange(catHeaderRow, 5, 2, 3).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  }

  // BAGIAN 4: Rekap Arus Kas Per Bulan (A:H flush dengan banner, D:E merge untuk Arus Kas Bersih agar tidak terpotong spacer kolom D!)
  const belowTablesRow = Math.max(posStart + posValues.length + 1, catEndRow + 3) + 1;
  sheet.getRange(belowTablesRow, 1, 1, 3).setValues([['REKAP ARUS KAS PER BULAN', 'PEMASUKAN', 'PENGELUARAN']]);
  sheet.getRange(belowTablesRow, 4, 1, 2).merge().setValue('ARUS KAS BERSIH');
  sheet.getRange(belowTablesRow, 6, 1, 3).merge().setValue('STATUS');
  sheet.getRange(belowTablesRow, 1, 1, 8)
    .setFontFamily('Arial').setFontSize(9).setFontWeight('bold')
    .setBackground('#1e293b').setFontColor('#ffffff').setVerticalAlignment('middle');
  sheet.getRange(belowTablesRow, 2, 1, 4).setHorizontalAlignment('right');
  sheet.getRange(belowTablesRow, 6, 1, 3).setHorizontalAlignment('center');
  sheet.setRowHeight(belowTablesRow, 28);

  const months = Object.keys(ctx.monthlyAgg).sort().reverse();
  let monthHeaderForChart = belowTablesRow;
  let monthEndForChart = belowTablesRow;

  if (months.length > 0) {
    const mStart = belowTablesRow + 1;
    months.forEach((m, idx) => {
      const r = mStart + idx;
      const isSurplus = (ctx.monthlyAgg[m].income || 0) >= (ctx.monthlyAgg[m].expense || 0);
      const rowBg = idx % 2 === 1 ? '#f8fafc' : '#ffffff';

      sheet.getRange(r, 1, 1, 3).setValues([[m, ctx.monthlyAgg[m].income || 0, ctx.monthlyAgg[m].expense || 0]])
        .setFontFamily('Arial').setFontSize(9).setVerticalAlignment('middle')
        .setBackground(rowBg).setFontColor('#0f172a');
      sheet.getRange(r, 1).setHorizontalAlignment('center');
      sheet.getRange(r, 2, 1, 2).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');

      sheet.getRange(r, 4, 1, 2).merge()
        .setFormula('=B' + r + '-C' + r)
        .setNumberFormat('"Rp "#,##0')
        .setFontFamily('Arial').setFontSize(9).setFontWeight('bold')
        .setBackground(rowBg).setFontColor('#0f172a')
        .setHorizontalAlignment('right').setVerticalAlignment('middle');

      sheet.getRange(r, 6, 1, 3).merge()
        .setFormula('=IF(D' + r + '>=0' + sep + '"Surplus (Hemat)"' + sep + '"Defisit (Boros)")')
        .setFontFamily('Arial').setFontSize(9).setFontWeight('bold')
        .setBackground(isSurplus ? '#dcfce7' : '#ffe4e6')
        .setFontColor(isSurplus ? '#166534' : '#9f1239')
        .setHorizontalAlignment('center').setVerticalAlignment('middle');
    });
    sheet.setRowHeights(mStart, months.length, 26);

    monthEndForChart = mStart + months.length - 1;
    const totalR = monthEndForChart + 1;
    sheet.getRange(totalR, 1).setValue('TOTAL SEMUA BULAN');
    sheet.getRange(totalR, 2).setFormula('=SUM(B' + mStart + ':B' + monthEndForChart + ')');
    sheet.getRange(totalR, 3).setFormula('=SUM(C' + mStart + ':C' + monthEndForChart + ')');
    sheet.getRange(totalR, 4, 1, 2).merge().setFormula('=SUM(D' + mStart + ':D' + monthEndForChart + ')');
    sheet.getRange(totalR, 6, 1, 3).merge().setFormula('=IF(D' + totalR + '>=0' + sep + '"Surplus"' + sep + '"Defisit")');
    sheet.getRange(totalR, 1, 1, 8)
      .setFontFamily('Arial').setFontSize(9).setFontWeight('bold').setBackground('#e2e8f0').setVerticalAlignment('middle');
    sheet.getRange(totalR, 2, 1, 4).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
    sheet.getRange(totalR, 6, 1, 3).setHorizontalAlignment('center');
    sheet.setRowHeight(totalR, 28);
    sheet.getRange(belowTablesRow, 1, months.length + 2, 8).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  } else {
    sheet.getRange(belowTablesRow + 1, 1, 1, 8).merge().setValue('Belum ada data transaksi bulanan.').setFontStyle('italic').setFontColor('#64748b');
    sheet.getRange(belowTablesRow, 1, 2, 8).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  }

  // Lebar kolom rapi & proporsional (cukup lega untuk KPI, teks & nominal besar)
  sheet.setColumnWidth(1, 265);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 240);
  sheet.setColumnWidth(4, 24); // Spacer kolom D
  sheet.setColumnWidth(5, 225);
  sheet.setColumnWidth(6, 155);
  sheet.setColumnWidth(7, 115);
  sheet.setColumnWidth(8, 135);

  sheet.setFrozenRows(2);
  SpreadsheetApp.flush();

  // 3 GRAFIK OTOMATIS (dibangun ulang rapi setiap kali sync atau rapikan template)
  {
    const chartAnchorRow = Math.max(monthEndForChart + 3, belowTablesRow + 4);
    try {
      // Chart 1: Komposisi Saldo Digital vs Cash
      if (posSumBase > 0) {
        const walletChart = sheet.newChart()
          .setChartType(Charts.ChartType.PIE)
          .addRange(sheet.getRange(7, 5, 3, 2))
          .setOption('title', 'Perbandingan Saldo Digital vs Cash')
          .setOption('pieHole', 0.45)
          .setOption('colors', ['#3b82f6', '#f59e0b'])
          .setOption('legend', { position: 'bottom' })
          .setOption('width', 380)
          .setOption('height', 260)
          .setPosition(chartAnchorRow, 1, 0, 0)
          .build();
        sheet.insertChart(walletChart);
      }

      // Chart 2: Distribusi Pengeluaran per Kategori
      if (cats.length > 0) {
        const catChart = sheet.newChart()
          .setChartType(Charts.ChartType.PIE)
          .addRange(sheet.getRange(catHeaderRow, 5, cats.length + 1, 2))
          .setOption('title', 'Distribusi Pengeluaran per Kategori')
          .setOption('pieHole', 0.45)
          .setOption('legend', { position: 'right' })
          .setOption('width', 440)
          .setOption('height', 260)
          .setPosition(chartAnchorRow, 5, 0, 0)
          .build();
        sheet.insertChart(catChart);
      }

      // Chart 3: Arus Kas Bulanan (Pemasukan vs Pengeluaran)
      if (months.length > 0) {
        const cashflowChart = sheet.newChart()
          .setChartType(Charts.ChartType.COLUMN)
          .addRange(sheet.getRange(monthHeaderForChart, 1, months.length + 1, 3))
          .setOption('title', 'Tren Pemasukan vs Pengeluaran per Bulan')
          .setOption('colors', ['#10b981', '#f43f5e'])
          .setOption('legend', { position: 'top' })
          .setOption('width', 850)
          .setOption('height', 280)
          .setPosition(chartAnchorRow + 14, 1, 0, 0)
          .build();
        sheet.insertChart(cashflowChart);
      }
    } catch (_) {
      // Tetap sukses walau environment tertentu membatasi chart
    }
  }
}

// ============================================================================
// FUNGSI UTILITAS TABEL RAPI (BATCH STYLING — CEPAT & ANTI TIMEOUT)
// ============================================================================
function safeClearSheet(sheet) {
  try {
    const f = sheet.getFilter();
    if (f) f.remove();
  } catch (_) {}
  try {
    sheet.getBandings().forEach((b) => b.remove());
  } catch (_) {}
  try {
    const maxR = Math.max(1, sheet.getMaxRows());
    const maxC = Math.max(1, sheet.getMaxColumns());
    sheet.getRange(1, 1, maxR, maxC).breakApart();
  } catch (_) {}
  sheet.clear();
  sheet.clearConditionalFormatRules();
}

function writeStyledTable(sheet, rows, opts) {
  const options = opts || {};
  safeClearSheet(sheet);

  if (!rows || !rows.length) return;

  const numRows = rows.length;
  const numCols = rows[0].length;
  const dataCount = numRows - 1;

  sheet.getRange(1, 1, numRows, numCols).setValues(rows)
    .setFontFamily('Arial').setFontSize(9.5).setVerticalAlignment('middle');

  // Header
  sheet.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground(options.headerColor || '#059669')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center')
    .setWrap(true);
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 34);

  if (options.tabColor) {
    try { sheet.setTabColor(options.tabColor); } catch (_) {}
  }

  let lastStyledRow = numRows;

  if (dataCount > 0) {
    // Zebra striping batch (jauh lebih cepat dari loop per baris)
    const bgs = [];
    for (let r = 0; r < dataCount; r++) {
      const bg = r % 2 === 1 ? '#f8fafc' : '#ffffff';
      bgs.push(new Array(numCols).fill(bg));
    }
    sheet.getRange(2, 1, dataCount, numCols).setBackgrounds(bgs).setWrap(true);
    sheet.setRowHeights(2, dataCount, 26);

    // Alignment kolom batch
    const aligns = [];
    for (let c = 1; c <= numCols; c++) {
      if ((options.currencyCols && options.currencyCols.indexOf(c) !== -1) ||
          (options.percentIntCols && options.percentIntCols.indexOf(c) !== -1)) {
        aligns.push('right');
      } else if ((options.centerCols && options.centerCols.indexOf(c) !== -1) || options.idCol === c) {
        aligns.push('center');
      } else {
        aligns.push('left');
      }
    }
    const alignMatrix = [];
    for (let r = 0; r < dataCount; r++) alignMatrix.push(aligns);
    sheet.getRange(2, 1, dataCount, numCols).setHorizontalAlignments(alignMatrix);

    // Format Tanggal
    if (options.dateCols && options.dateCols.length) {
      options.dateCols.forEach((colIdx) => {
        sheet.getRange(2, colIdx, dataCount, 1).setNumberFormat('yyyy-mm-dd');
      });
    }

    // Format Rupiah
    if (options.currencyCols && options.currencyCols.length) {
      options.currencyCols.forEach((colIdx) => {
        sheet.getRange(2, colIdx, dataCount, 1).setNumberFormat('"Rp "#,##0');
      });
    }

    // Format Persentase bulat (contoh: 50 -> 50%)
    if (options.percentIntCols && options.percentIntCols.length) {
      options.percentIntCols.forEach((colIdx) => {
        sheet.getRange(2, colIdx, dataCount, 1).setNumberFormat('0"%"');
      });
    }

    // Kolom ID dibuat kecil & redup agar rapi
    if (options.idCol) {
      sheet.getRange(2, options.idCol, dataCount, 1)
        .setFontSize(8).setFontColor('#94a3b8').setFontStyle('italic');
    }

    // Filter otomatis (hanya mencakup baris data, tidak ikut baris TOTAL)
    if (options.enableFilter) {
      try {
        sheet.getRange(1, 1, numRows, numCols).createFilter();
      } catch (_) {}
    }

    // Conditional formatting (status teks & angka minus)
    const rules = [];
    if (options.statusRules && options.statusRules.length) {
      options.statusRules.forEach((sr) => {
        try {
          const rng = sheet.getRange(2, sr.col, dataCount, 1);
          rules.push(
            SpreadsheetApp.newConditionalFormatRule()
              .whenTextEqualTo(sr.text)
              .setBackground(sr.bg)
              .setFontColor(sr.fg)
              .setBold(true)
              .setRanges([rng])
              .build()
          );
        } catch (_) {}
      });
    }
    if (options.negativeCols && options.negativeCols.length) {
      options.negativeCols.forEach((colIdx) => {
        try {
          const rng = sheet.getRange(2, colIdx, dataCount, 1);
          rules.push(
            SpreadsheetApp.newConditionalFormatRule()
              .whenNumberLessThan(0)
              .setFontColor('#be123c')
              .setBackground('#ffe4e6')
              .setBold(true)
              .setRanges([rng])
              .build()
          );
        } catch (_) {}
      });
    }
    if (rules.length) {
      try { sheet.setConditionalFormatRules(rules); } catch (_) {}
    }

    // Ringkasan khusus sheet Transaksi (Pisah Pemasukan, Pengeluaran, & Selisih Bersih via SUMIF)
    if (options.txSummaryFooter) {
      const tColL = columnToLetter(options.txSummaryFooter.typeCol);
      const aCol = options.txSummaryFooter.amountCol;
      const aColL = columnToLetter(aCol);
      const rIn = numRows + 1;
      const rOut = numRows + 2;
      const rNet = numRows + 3;

      // Merge kolom A sampai sebelum kolom Nominal agar label tidak terpotong!
      const sep = getFormulaSep(sheet.getParent());
      const labelSpan = Math.max(1, aCol - 1);
      sheet.getRange(rIn, 1, 1, labelSpan).merge().setValue('TOTAL PEMASUKAN (' + dataCount + ' transaksi)').setHorizontalAlignment('right');
      sheet.getRange(rIn, aCol).setFormula('=SUMIF(' + tColL + '2:' + tColL + numRows + sep + '"Pemasukan"' + sep + aColL + '2:' + aColL + numRows + ')');
      sheet.getRange(rIn, 1, 1, numCols).setBackground('#dcfce7').setFontColor('#166534').setFontWeight('bold').setVerticalAlignment('middle');

      sheet.getRange(rOut, 1, 1, labelSpan).merge().setValue('TOTAL PENGELUARAN').setHorizontalAlignment('right');
      sheet.getRange(rOut, aCol).setFormula('=SUMIF(' + tColL + '2:' + tColL + numRows + sep + '"Pengeluaran"' + sep + aColL + '2:' + aColL + numRows + ')');
      sheet.getRange(rOut, 1, 1, numCols).setBackground('#ffe4e6').setFontColor('#9f1239').setFontWeight('bold').setVerticalAlignment('middle');

      sheet.getRange(rNet, 1, 1, labelSpan).merge().setValue('SELISIH BERSIH (MASUK - KELUAR)').setHorizontalAlignment('right');
      sheet.getRange(rNet, aCol).setFormula('=' + aColL + rIn + '-' + aColL + rOut);
      sheet.getRange(rNet, 1, 1, numCols).setBackground('#e2e8f0').setFontColor('#0f172a').setFontWeight('bold').setVerticalAlignment('middle');

      sheet.getRange(rIn, aCol, 3, 1).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
      sheet.setRowHeights(rIn, 3, 27);
      lastStyledRow = rNet;
    } else if (options.sumCols && options.sumCols.length) {
      // Baris TOTAL otomatis dengan rumus =SUM(...)
      const totalRow = numRows + 1;
      const firstSumCol = Math.min.apply(null, options.sumCols);
      if (firstSumCol > 2) {
        sheet.getRange(totalRow, 1, 1, firstSumCol - 1).merge()
          .setValue('TOTAL (' + dataCount + ' baris)')
          .setHorizontalAlignment('right');
      } else {
        sheet.getRange(totalRow, 1).setValue('TOTAL (' + dataCount + ')').setHorizontalAlignment('left');
      }
      options.sumCols.forEach((colIdx) => {
        const colLetter = columnToLetter(colIdx);
        sheet.getRange(totalRow, colIdx).setFormula('=SUM(' + colLetter + '2:' + colLetter + numRows + ')');
        if (options.currencyCols && options.currencyCols.indexOf(colIdx) !== -1) {
          sheet.getRange(totalRow, colIdx).setNumberFormat('"Rp "#,##0').setHorizontalAlignment('right');
        } else if (options.percentIntCols && options.percentIntCols.indexOf(colIdx) !== -1) {
          sheet.getRange(totalRow, colIdx).setNumberFormat('0"%"').setHorizontalAlignment('right');
        }
      });
      sheet.getRange(totalRow, 1, 1, numCols)
        .setFontWeight('bold')
        .setBackground('#e2e8f0')
        .setFontColor('#0f172a')
        .setVerticalAlignment('middle');
      sheet.setRowHeight(totalRow, 28);
      lastStyledRow = totalRow;
    }
  } else if (options.enableFilter) {
    try {
      sheet.getRange(1, 1, 1, numCols).createFilter();
    } catch (_) {}
  }

  sheet.getRange(1, 1, lastStyledRow, numCols)
    .setBorder(true, true, true, true, true, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);

  SpreadsheetApp.flush();
  autoFitSheetColumns(sheet, numCols, options.idCol);
}

function autoFitSheetColumns(sheet, numCols, idCol) {
  try {
    sheet.autoResizeColumns(1, numCols);
    for (let c = 1; c <= numCols; c++) {
      if (idCol && c === idCol) {
        sheet.setColumnWidth(c, 115);
      } else {
        const w = sheet.getColumnWidth(c);
        sheet.setColumnWidth(c, Math.min(420, Math.max(115, w + 28)));
      }
    }
  } catch (_) {}
}

function columnToLetter(col) {
  let temp;
  let letter = '';
  let c = col;
  while (c > 0) {
    temp = (c - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    c = (c - temp - 1) / 26;
  }
  return letter;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
