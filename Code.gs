/**
 * SABS FINANCE MANAGEMENT - Backend (Google Apps Script) - SATU FILE, arsitektur SOLID.
 * Pasang di: Spreadsheet > Extensions > Apps Script (container-bound).
 *
 * Pemasangan / pembaruan:
 *  1. Ganti seluruh isi Code.gs dengan file ini (hapus Fitur.gs / Fitur2.gs bila masih ada).
 *  2. Jalankan setupSemua() sekali (aman diulang), lalu pasangJadwal() sekali.
 *  3. Deploy > Manage deployments > Edit > New version.
 *
 * PETA SOLID (urutan di file = urutan ketergantungan):
 *  1. KONFIGURASI    : data murni, tanpa logika.
 *  2. Util           : fungsi murni (S: satu tugas, tanpa efek samping).
 *  3. AuditLog       : hanya mencatat riwayat.
 *  4. SheetDb        : satu-satunya kelas yang menyentuh sheet (S, D: layanan bergantung padanya, bukan pada SpreadsheetApp).
 *  5. Auth           : PasswordHasher, SessionStore, AuthService, PinService, UserService.
 *  6. Kebijakan      : PeriodGuard, ApprovalPolicy, TrxInput (aturan bisnis terpisah dari penyimpanan).
 *  7. Layanan        : TransaksiService, PembelaanService, HutangService, ModulService, MasterService,
 *                      TahunBukuService, FileService, BackupService, RecurringService, SummaryService, SnapshotService.
 *  8. Container      : satu tempat merangkai dependensi (D: injeksi lewat konstruktor).
 *  9. Router         : tabel aksi -> {peran, kunci, handler}. Aksi baru = tambah satu entri, tanpa mengubah router (O).
 * 10. Titik masuk    : fungsi publik tipis (doGet, doPost, api, apiX, login, setup*, pemicu waktu).
 *
 * PERBAIKAN UTAMA (dibanding versi lama):
 *  - Mass-assignment: klien tidak lagi bisa mengisi persetujuan/oleh/ref_type/transfer_id/dihapus lewat API transaksi.
 *  - Formula injection: teks yang diawali = + - @ dikirim ke sheet sebagai teks.
 *  - Sesi divalidasi ke tabel USER di setiap panggilan (nonaktif / ganti peran / ganti password = langsung keluar).
 *  - deleteTrxBatch: id ganda tidak lagi menghapus baris yang salah.
 *  - no_bukti unik (berbasis nomor id), tidak lagi memakai jumlah baris.
 *  - Penghapusan kas tertaut modul zakat kini menghormati penguncian periode; impor CSV tak bisa menautkan trx_id sembarang.
 *  - tutupTahun: tidak membuat "pos hantu", tidak membuang baris tanpa id, arsip aman dari formula.
 *  - Kolom 'terakhir' & 'jatuh_tempo' dibaca benar walau sel berubah jadi Date (mencegah transaksi berulang ganda).
 *  - Validasi: tanggal, nominal terhingga, pos dana ada, URL harus https, kode jenis setoran berformat aman.
 *  - Password awal acak (tidak lagi admin123 / bendahara123).
 *
 * PERFORMA:
 *  - Nomor id dicadangkan dari memori (tidak membaca ulang kolom A tiap simpan).
 *  - Simpan massal = validasi dulu, lalu satu kali tulis per blok baris; audit ditulis satu kali.
 *  - Hapus / setujui memakai indeks id (tidak membaca seluruh tabel untuk satu baris).
 *  - Hapus banyak setoran dikumpulkan lalu dihapus per blok.
 */

/* ====================================================================
 *  1. KONFIGURASI
 * ==================================================================== */
const TZ = 'Asia/Jakarta';
const TEXT_COLS = ['tanggal', 'periode', 'tanggal_bayar', 'dibuat', 'diubah', 'waktu', 'dihapus', 'no_bukti', 'tanggal_beli', 'disetujui_pada', 'jatuh_tempo', 'terakhir'];
const DATE_COLS = ['tanggal', 'tanggal_bayar', 'tanggal_beli', 'jatuh_tempo'];
const MONTH_COLS = ['periode', 'terakhir'];
const TABLES = ['TRANSAKSI', 'MASTER_POS_DANA', 'MASTER_KATEGORI', 'MASTER_PEMBAYAR', 'MASTER_JENIS_BAYAR',
  'DETAIL_PEMBAYARAN', 'TRANSFER_ANTAR_KAS', 'REKONSILIASI', 'PENGATURAN'];
const LOADX_TABLES = ['TEMPLATE_TRX', 'HUTANG', 'CICILAN_HUTANG', 'BATAS_WEWENANG', 'ZAKAT_MUZAKKI', 'ZAKAT_PENYALURAN', 'ASET', 'ARSIP_DOK', 'SERAH_TERIMA'];
const CACHEABLE_TABLES = ['MASTER_POS_DANA', 'MASTER_KATEGORI', 'MASTER_PEMBAYAR', 'MASTER_JENIS_BAYAR', 'PENGATURAN', 'USER', 'BATAS_WEWENANG', 'TEMPLATE_TRX', 'SERAH_TERIMA'];
const FRESH_ON_BOOTSTRAP = ['TRANSAKSI', 'DETAIL_PEMBAYARAN', 'TRANSFER_ANTAR_KAS', 'REKONSILIASI'];
const PK = { MASTER_JENIS_BAYAR: 'kode', PENGATURAN: 'key', USER: 'username' };
const PREFIX = { TRANSAKSI: 'TRX', MASTER_POS_DANA: 'POS', MASTER_KATEGORI: 'KAT', MASTER_PEMBAYAR: 'PBY',
  DETAIL_PEMBAYARAN: 'DTL', TRANSFER_ANTAR_KAS: 'TRF', REKONSILIASI: 'REK',
  BATAS_WEWENANG: 'BTS', ZAKAT_MUZAKKI: 'MZK', ZAKAT_PENYALURAN: 'SLR', ASET: 'AST', ARSIP_DOK: 'DOK', SERAH_TERIMA: 'SRT', TEMPLATE_TRX: 'TPL' };
const ID_WIDTH = { TRANSAKSI: 5, DETAIL_PEMBAYARAN: 5, MASTER_PEMBAYAR: 3, MASTER_POS_DANA: 2, MASTER_KATEGORI: 2, TRANSFER_ANTAR_KAS: 2, REKONSILIASI: 2 };
const ID_WIDTH_DEFAULT = 4;

const ANY_ROLE = ['ADMIN', 'BENDAHARA', 'PENGURUS'];
const WRITE_ROLES = ['ADMIN', 'BENDAHARA'];          // PENGURUS hanya baca, tetapi boleh memutuskan persetujuan
const ADMIN_ONLY = ['ADMIN'];
const APPROVER_ROLES = ['ADMIN', 'PENGURUS'];

const MIME_BUKTI = ['image/jpeg', 'image/png', 'image/webp', 'image/gif', 'application/pdf'];
const MIME_DOK = MIME_BUKTI.concat(['application/msword', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'application/vnd.ms-excel', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet']);

const NEW_SHEETS = {
  TEMPLATE_TRX: ['id', 'nama', 'jenis', 'pos_id', 'kategori', 'uraian', 'nominal', 'metode', 'sumber', 'status', 'ulang', 'tgl_ulang', 'terakhir', 'dibuat', 'diubah'],
  BATAS_WEWENANG: ['id', 'role', 'pos_id', 'maks', 'aktif', 'dibuat', 'diubah'],
  ZAKAT_MUZAKKI: ['id', 'tahun', 'jenis', 'nama', 'jiwa', 'bentuk', 'beras_kg', 'uang', 'tanggal', 'metode', 'pos_id', 'trx_id', 'keterangan', 'dibuat', 'diubah'],
  ZAKAT_PENYALURAN: ['id', 'tahun', 'jenis', 'mustahik', 'golongan', 'bentuk', 'beras_kg', 'uang', 'tanggal', 'pos_id', 'trx_id', 'keterangan', 'dibuat', 'diubah'],
  ASET: ['id', 'kode', 'nama', 'kategori', 'tanggal_beli', 'nilai', 'kondisi', 'lokasi', 'penanggung_jawab', 'trx_id', 'keterangan', 'dibuat', 'diubah'],
  ARSIP_DOK: ['id', 'tahun', 'kategori', 'judul', 'nomor', 'tanggal', 'url', 'keterangan', 'dibuat', 'diubah'],
  SERAH_TERIMA: ['id', 'kelompok', 'judul', 'keterangan', 'penanggung_jawab', 'dibuat', 'diubah'],
  HUTANG: ['id', 'jenis', 'pihak', 'tanggal', 'jatuh_tempo', 'pokok', 'pos_id', 'keterangan', 'trx_id', 'dibuat', 'diubah'],
  CICILAN_HUTANG: ['id', 'hutang_id', 'tanggal', 'nominal', 'metode', 'keterangan', 'trx_id', 'dibuat', 'diubah']
};
const MOD_TABLES = ['BATAS_WEWENANG', 'ZAKAT_MUZAKKI', 'ZAKAT_PENYALURAN', 'ASET', 'ARSIP_DOK', 'SERAH_TERIMA'];
const MOD_BATCH_TABLES = ['ZAKAT_MUZAKKI', 'ZAKAT_PENYALURAN', 'ASET'];
const EDITABLE_TRX = ['tanggal', 'pos_id', 'kategori', 'metode', 'sumber', 'keterangan', 'verifikasi'];
/** Satu-satunya kolom transaksi yang boleh diisi klien. Sisanya (persetujuan, oleh, ref_*, transfer_id, dihapus) hanya diisi server. */
const TRX_INPUT_FIELDS = ['id', 'tanggal', 'jenis', 'pos_id', 'kategori', 'uraian', 'nominal', 'metode', 'sumber', 'keterangan', 'verifikasi', 'bukti_url', 'no_bukti'];

const MASTER_RULES = {
  MASTER_POS_DANA: { required: ['nama'], numeric: ['saldo_awal', 'saldo_min', 'imprest'] },
  MASTER_KATEGORI: { required: ['nama'] },
  MASTER_PEMBAYAR: { required: ['nama'], numeric: ['ir_standar', 'kas_standar', 'qurban_standar', 'dansos_standar'] },
  MASTER_JENIS_BAYAR: { required: ['kode', 'nama'], pattern: { kode: /^[A-Za-z0-9_-]{1,12}$/ } },
  REKONSILIASI: { required: ['pos_id', 'tanggal'], numeric: ['saldo_sistem', 'saldo_aktual', 'selisih'], pattern: { tanggal: /^\d{4}-\d{2}-\d{2}$/ } }
};

const SESSION_TTL = 21600;      // detik (maksimum CacheService = 6 jam)
const TABLE_CACHE_TTL = 90;     // detik
const MAX_LOGIN_FAIL = 5;
const LOCK_WAIT_MS = 20000;
const LOCK_SETTING = 'tutup_buku_s.d.';

/* ====================================================================
 *  2. UTIL (fungsi murni)
 * ==================================================================== */
const Util = {
  now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); },
  today() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); },
  isDate(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s == null ? '' : s)); },
  /** Hanya https:// tanpa spasi/kutip. Menolak javascript:, data:, dll. Kosong bila tidak valid. */
  safeUrl(u) { u = String(u == null ? '' : u).trim(); return /^https:\/\/[^\s"'<>]+$/i.test(u) ? u : ''; },
  /** Teks berawalan = + - @ dikirim sebagai teks (awalan ' dibuang Sheets), kecuali kolom teks-baku. */
  cellSafe(v, col) { return (typeof v === 'string' && !TEXT_COLS.includes(col) && /^[=+\-@]/.test(v)) ? "'" + v : v; },
  rupiah(n) { return (n < 0 ? '-' : '') + 'Rp' + String(Math.abs(Math.round(+n || 0))).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); },
  lastDayOfMonth(periode) {
    const d = new Date(Date.UTC(+periode.slice(0, 4), +periode.slice(5, 7), 0)).getUTCDate();
    return periode + '-' + ('0' + d).slice(-2);
  },
  cleanName(n, def) { return String(n || def).replace(/[\\/:*?"<>|]/g, '_').slice(0, 120); },
  sum(arr, f) { return arr.reduce((s, x) => s + (+f(x) || 0), 0); },
  newId(prefix) { return prefix + '-' + Date.now().toString(36).toUpperCase() + Utilities.getUuid().slice(0, 3).toUpperCase(); }
};

function convCell_(v, k) {
  if (!(v instanceof Date)) return v;
  const fmt = MONTH_COLS.includes(k) ? 'yyyy-MM' : DATE_COLS.includes(k) ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss';
  return Utilities.formatDate(v, TZ, fmt);
}

/* ====================================================================
 *  3. AUDIT LOG
 * ==================================================================== */
class AuditLog {
  constructor(sheetProvider) { this.getSheet = sheetProvider; this.buf = []; }
  log(user, aksi, tabel, id, before, after) {
    const cut = o => (o ? JSON.stringify(o).slice(0, 45000) : '');
    this.buf.push([Util.now(), user, aksi, tabel, id, cut(before), cut(after)]);
  }
  flush() {
    const rows = this.buf;
    this.buf = [];
    if (!rows.length) return;
    const s = this.getSheet();
    if (!s) return;
    if (rows.length === 1) s.appendRow(rows[0]);
    else s.getRange(s.getLastRow() + 1, 1, rows.length, 7).setValues(rows);
  }
  recent(limit) {
    const s = this.getSheet();
    if (!s || s.getLastRow() < 2) return [];
    const take = Math.min(limit, s.getLastRow() - 1);
    const raw = s.getRange(s.getLastRow() - take + 1, 1, take, 7).getValues(), out = new Array(take);
    for (let i = 0; i < take; i++) {
      const r = raw[take - 1 - i];
      out[i] = { waktu: convCell_(r[0], 'waktu'), user: r[1], aksi: r[2], tabel: r[3], id: r[4], sebelum: r[5], sesudah: r[6] };
    }
    return out;
  }
}

/* ====================================================================
 *  4. SHEET DB (satu-satunya akses ke sheet)
 * ==================================================================== */
class SheetDb {
  constructor(audit) {
    this.audit = audit;
    this._ss = null;
    this.sheets = Object.create(null);
    this.hdr = Object.create(null);
    this.rows = Object.create(null);   // cache baris per eksekusi
    this.idx = Object.create(null);    // id -> nomor baris
    this.vals = Object.create(null);   // snapshot nilai (hanya mode tertunda)
    this.pend = Object.create(null);   // sheet -> Map(nomor baris -> array)
    this.nr = Object.create(null);     // sheet -> nomor baris baru berikutnya (mode tertunda)
    this.seq = Object.create(null);    // sheet -> nomor urut terbesar yang sudah dicadangkan
    this.deferMode = false;
  }
  get ss() { return this._ss || (this._ss = SpreadsheetApp.getActive()); }
  sheet(name) { return this.sheets[name] || (this.sheets[name] = this.ss.getSheetByName(name)); }
  forgetSheets() { this.sheets = Object.create(null); }

  headers(name) {
    if (this.hdr[name]) return this.hdr[name];
    const s = this.sheet(name);
    return (this.hdr[name] = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0]);
  }

  /** Baca seluruh tabel sebagai array objek. fresh=true melewati cache 90 dtk. */
  read(name, fresh) {
    if (!fresh && this.rows[name]) return this.rows[name];
    const cacheable = CACHEABLE_TABLES.includes(name);
    if (!fresh && cacheable) {
      try {
        const c = CacheService.getScriptCache().get('TBL_' + name);
        if (c) { const parsed = JSON.parse(c); this.rows[name] = parsed; return parsed; }
      } catch (e) {}
    }
    const s = this.sheet(name);
    if (!s) return [];
    const lastRow = s.getLastRow(), lastCol = s.getLastColumn();
    if (lastRow < 2 || lastCol < 1) { this.rows[name] = []; return []; }
    const v = s.getRange(1, 1, lastRow, lastCol).getValues();
    const h = v.shift();
    this.hdr[name] = h;
    const pk = PK[name] || 'id', pkIdx = h.indexOf(pk), colLen = h.length;
    const colFmt = h.map(k => MONTH_COLS.includes(k) ? 'yyyy-MM' : DATE_COLS.includes(k) ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
    const out = [];
    for (let i = 0; i < v.length; i++) {
      const r = v[i];
      if (pkIdx >= 0 && (r[pkIdx] === '' || r[pkIdx] == null)) continue;
      const o = {};
      for (let j = 0; j < colLen; j++) {
        const c = r[j];
        o[h[j]] = c instanceof Date ? Utilities.formatDate(c, TZ, colFmt[j]) : c;
      }
      out.push(o);
    }
    this.rows[name] = out;
    if (cacheable) {
      try {
        const ser = JSON.stringify(out);
        if (ser.length < 95000) CacheService.getScriptCache().put('TBL_' + name, ser, TABLE_CACHE_TTL);
      } catch (e) {}
    }
    return out;
  }
  readSafe(name) { return this.sheet(name) ? this.read(name) : []; }
  setting(key) { const r = this.read('PENGATURAN').find(x => x.key === key); return r ? r.value : ''; }

  idIndex(name) {
    if (this.idx[name]) return this.idx[name];
    const m = new Map(), s = this.sheet(name), c = this.headers(name).indexOf(PK[name] || 'id') + 1;
    if (c && s.getLastRow() > 1) {
      const vals = s.getRange(2, c, s.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < vals.length; i++) { const k = String(vals[i][0]); if (!m.has(k)) m.set(k, i + 2); }
    }
    return (this.idx[name] = m);
  }
  findRow(name, key) { return this.idIndex(name).get(String(key)) || 0; }

  readRow(name, row) {
    const h = this.headers(name), o = {}, p = this.pend[name];
    let v = p && p.get(row);
    if (!v && this.deferMode) {
      const all = this.vals[name] || (this.vals[name] = this.sheet(name).getDataRange().getValues());
      v = all[row - 1];
    }
    if (!v) v = this.sheet(name).getRange(row, 1, 1, h.length).getValues()[0];
    h.forEach((k, j) => { o[k] = convCell_(v[j], k); });
    return o;
  }

  /* ---- id ---- */
  formatId(name, num) {
    const prefix = PREFIX[name];
    if (!prefix) throw new Error('Tabel tanpa prefix ID: ' + name);
    const n = String(num), w = ID_WIDTH[name] || ID_WIDTH_DEFAULT;
    return prefix + '-' + '0'.repeat(Math.max(0, w - n.length)) + n;
  }
  maxSeq(name) {
    const s = this.sheet(name);
    let mx = 0;
    if (s && s.getLastRow() > 1) {
      const vals = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < vals.length; i++) { const n = parseInt(String(vals[i][0]).split('-')[1], 10); if (n > mx) mx = n; }
    }
    if (name === 'TRANSAKSI') mx = Math.max(mx, Number(this.setting('trx_id_base')) || 0);
    return mx;
  }
  /** Mencadangkan id berikutnya. Pembacaan kolom A hanya sekali per eksekusi per tabel. */
  nextId(name) {
    if (this.seq[name] === undefined) this.seq[name] = this.maxSeq(name);
    this.seq[name] += 1;
    return this.formatId(name, this.seq[name]);
  }

  /* ---- tulis ---- */
  /** Simpan (insert/update) satu objek. Mengembalikan objek tersimpan. */
  upsert(name, obj, user, opts) {
    opts = opts || {};
    const pk = PK[name] || 'id', h = this.headers(name), s = this.sheet(name);
    if (!obj[pk]) obj[pk] = this.nextId(name);
    const row = this.findRow(name, obj[pk]);
    const before = row ? this.readRow(name, row) : null;
    const merged = Object.assign({}, before || {}, obj);
    const ts = Util.now();
    if (h.includes('diubah')) merged.diubah = ts;
    if (!row && h.includes('dibuat')) merged.dibuat = ts;
    const arr = h.map(k => merged[k] === undefined ? '' : merged[k]);
    if (this.deferMode) {
      let target = row;
      if (!target) {
        target = this.nr[name] || (s.getLastRow() + 1);
        this.nr[name] = target + 1;
        this.idIndex(name).set(String(obj[pk]), target);
      }
      (this.pend[name] || (this.pend[name] = new Map())).set(target, arr);
    } else {
      const target = row || (s.getLastRow() + 1);
      if (!row) this._formatNewRows(s, h, target, 1);
      s.getRange(target, 1, 1, h.length).setValues([arr.map((v, i) => Util.cellSafe(v, h[i]))]);
      if (!row) this.idIndex(name).set(String(obj[pk]), target);
    }
    this.dropRows(name);
    if (!opts.skipAudit) this.audit.log(user, row ? 'UBAH' : 'TAMBAH', name, obj[pk], before, merged);
    return merged;
  }

  /** Jalankan fn dalam mode tulis tertunda: semua upsert ditulis per blok baris berurutan di akhir. */
  deferred(fn) {
    this.deferMode = true;
    try { return fn(); }
    finally { try { this.flush(); } finally { this.deferMode = false; } }
  }
  flush() {
    Object.keys(this.pend).forEach(name => { const m = this.pend[name]; if (m && m.size) this._writeRows(name, m); });
    this.pend = Object.create(null);
    this.nr = Object.create(null);
    this.vals = Object.create(null);
  }
  _writeRows(name, rowMap) {
    const s = this.sheet(name), h = this.headers(name);
    const rows = Array.from(rowMap.keys()).sort((a, b) => a - b);
    const maxRow = rows[rows.length - 1], lastRow = s.getLastRow();
    if (s.getMaxRows() < maxRow) s.insertRowsAfter(s.getMaxRows(), maxRow - s.getMaxRows());
    const firstNew = rows.find(r => r > lastRow);
    if (firstNew) this._formatNewRows(s, h, firstNew, maxRow - firstNew + 1);
    let i = 0;
    while (i < rows.length) {
      let j = i;
      while (j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
      const block = [];
      for (let k = i; k <= j; k++) {
        const raw = rowMap.get(rows[k]);
        block.push(raw.map((v, colIdx) => Util.cellSafe(v, h[colIdx])));
      }
      s.getRange(rows[i], 1, block.length, h.length).setValues(block);
      i = j + 1;
    }
  }
  _formatNewRows(s, h, startRow, count) {
    const first = h.findIndex(k => TEXT_COLS.includes(k));
    if (first < 0 || s.getRange(startRow, first + 1).getNumberFormat() === '@') return;
    h.forEach((k, i) => { if (TEXT_COLS.includes(k)) s.getRange(startRow, i + 1, count, 1).setNumberFormat('@'); });
  }

  /* ---- hapus ---- */
  remove(name, id, user) {
    this.flush();
    const row = this.findRow(name, id);
    if (!row) return false;
    const before = this.readRow(name, row);
    this.sheet(name).deleteRow(row);
    this.invalidate(name);
    this.audit.log(user, 'HAPUS', name, id, before, null);
    return true;
  }
  /** Hapus banyak id sekaligus (per blok baris, dari bawah ke atas). Mengembalikan jumlah terhapus. */
  removeMany(name, ids, user) {
    ids = [...new Set((ids || []).map(String))];
    if (!ids.length) return 0;
    this.flush();
    const pk = PK[name] || 'id', idx = this.idIndex(name);
    const byId = new Map(this.read(name).map(o => [String(o[pk]), o]));
    const rows = [];
    ids.forEach(id => {
      const r = idx.get(id);
      if (r) { rows.push(r); this.audit.log(user, 'HAPUS', name, id, byId.get(id) || null, null); }
    });
    if (rows.length) this.deleteRows(name, rows);
    return rows.length;
  }
  deleteRows(name, rowNums) {
    this.flush();
    const s = this.sheet(name), rows = [...new Set(rowNums)].sort((a, b) => b - a);
    let i = 0;
    while (i < rows.length) {
      const start = rows[i];
      let count = 1;
      while (i + count < rows.length && rows[i + count] === start - count) count++;
      s.deleteRows(start - count + 1, count);
      i += count;
    }
    this.invalidate(name);
  }

  /* ---- cache ---- */
  dropRows(name) {
    delete this.rows[name];
    if (CACHEABLE_TABLES.includes(name)) { try { CacheService.getScriptCache().remove('TBL_' + name); } catch (e) {} }
  }
  invalidate(name) {
    if (name) {
      delete this.hdr[name]; delete this.idx[name]; delete this.vals[name];
      this.dropRows(name);
    } else {
      this.hdr = Object.create(null); this.rows = Object.create(null); this.idx = Object.create(null); this.vals = Object.create(null);
      CACHEABLE_TABLES.forEach(n => { try { CacheService.getScriptCache().remove('TBL_' + n); } catch (e) {} });
    }
  }
}

/* ====================================================================
 *  5. AUTENTIKASI & PENGGUNA
 * ==================================================================== */
class PasswordHasher {
  constructor() { this._salt = null; }
  salt() { return this._salt !== null ? this._salt : (this._salt = PropertiesService.getScriptProperties().getProperty('SALT') || ''); }
  ensureSalt() {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('SALT')) props.setProperty('SALT', Utilities.getUuid());
    this._salt = null;
  }
  hash(p) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, this.salt() + p)); }
  hashPin(pin) { return this.hash('PIN:' + pin); }
}

class SessionStore {
  constructor() { this.cache = CacheService.getScriptCache(); }
  create(payload) { const token = Utilities.getUuid(); this.touch(token, payload); return token; }
  read(token) {
    const j = this.cache.get('T_' + token);
    if (!j) throw new Error('SESI_HABIS');
    return JSON.parse(j);
  }
  touch(token, payload) { this.cache.put('T_' + token, JSON.stringify(payload), SESSION_TTL); }
  destroy(token) { this.cache.remove('T_' + token); }
}

class AuthService {
  constructor(db, hasher, sessions, audit) { this.db = db; this.hasher = hasher; this.sessions = sessions; this.audit = audit; this.cache = CacheService.getScriptCache(); }
  _find(username) {
    const u = String(username).toLowerCase();
    return this.db.read('USER').find(x => String(x.username).toLowerCase() === u);
  }
  _pv(u) { return String(u.password_hash).slice(0, 12); }  // berubah bila password diganti -> sesi lama gugur
  _attempt(kind, username, verify, failMsg, lockMsg) {
    const key = kind + '_' + String(username).toLowerCase().slice(0, 100);
    if (+this.cache.get(key) >= MAX_LOGIN_FAIL) throw new Error(lockMsg);
    const u = this._find(username);
    if (!u || u.aktif !== 'Aktif' || !verify(u)) {
      this.cache.put(key, String((+this.cache.get(key) || 0) + 1), 900);
      Utilities.sleep(800);
      throw new Error(failMsg);
    }
    this.cache.remove(key);
    return u;
  }
  _open(u, aksi) {
    const token = this.sessions.create({ username: u.username, pv: this._pv(u) });
    this.audit.log(u.username, aksi, 'USER', u.username);
    this.audit.flush();
    return { token: token, nama: u.nama, role: u.role };
  }
  login(username, password) {
    const u = this._attempt('LF', username, x => x.password_hash === this.hasher.hash(password),
      'Username atau password salah.', 'Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
    return this._open(u, 'LOGIN');
  }
  loginPin(username, pin) {
    const u = this._attempt('PF', username, x => x.pin_hash && x.pin_hash === this.hasher.hashPin(pin),
      'Username atau PIN salah.', 'Terlalu banyak percobaan. Coba lagi 15 menit lagi atau masuk dengan password.');
    return this._open(u, 'LOGIN-PIN');
  }
  /** Validasi token + muat ulang pengguna dari tabel USER (peran/status selalu terbaru). */
  authenticate(token) {
    const s = this.sessions.read(token);
    const u = this._find(s.username);
    if (!u || u.aktif !== 'Aktif' || s.pv !== this._pv(u)) { this.sessions.destroy(token); throw new Error('SESI_HABIS'); }
    this.sessions.touch(token, s);
    return { username: u.username, nama: u.nama, role: u.role };
  }
}

class PinService {
  constructor(db, hasher, audit) { this.db = db; this.hasher = hasher; this.audit = audit; }
  has(username) { const u = this.db.read('USER').find(x => x.username === username); return !!(u && u.pin_hash); }
  change(action, p, me) {
    const u = this.db.read('USER').find(x => x.username === me.username), row = this.db.findRow('USER', me.username);
    if (!u || !row || u.password_hash !== this.hasher.hash(p.password || '')) throw new Error('Password saat ini salah.');
    const col = this.db.headers('USER').indexOf('pin_hash') + 1;
    if (!col) throw new Error('Jalankan setupFitur() dulu.');
    if (action === 'setPin') {
      if (!/^\d{4,8}$/.test(String(p.pin))) throw new Error('PIN harus 4-8 angka.');
      this.db.sheet('USER').getRange(row, col).setValue(this.hasher.hashPin(p.pin));
    } else this.db.sheet('USER').getRange(row, col).setValue('');
    this.db.invalidate('USER');
    this.audit.log(me.username, action === 'setPin' ? 'ATUR-PIN' : 'HAPUS-PIN', 'USER', me.username);
    return true;
  }
}

class UserService {
  constructor(db, hasher, audit) { this.db = db; this.hasher = hasher; this.audit = audit; }
  save(u, me) {
    const users = this.db.read('USER', true);
    const username = String(u.username || '').trim();
    if (!/^[A-Za-z0-9._-]{3,30}$/.test(username)) throw new Error('Username 3-30 karakter: huruf, angka, titik, strip, garis bawah.');
    if (!ANY_ROLE.includes(u.role)) throw new Error('Peran tidak valid.');
    if (u.password && String(u.password).length < 6) throw new Error('Password minimal 6 karakter.');
    const exist = users.find(x => String(x.username).toLowerCase() === username.toLowerCase());
    const key = exist ? exist.username : username;
    const aktif = u.aktif === 'Nonaktif' ? 'Nonaktif' : 'Aktif';
    const adminLain = users.filter(x => x.role === 'ADMIN' && x.aktif === 'Aktif' && x.username !== key);
    if (!(u.role === 'ADMIN' && aktif === 'Aktif') && !adminLain.length) throw new Error('Harus ada minimal satu ADMIN aktif.');
    const row = this.db.findRow('USER', key), s = this.db.sheet('USER');
    const pwd = u.password ? this.hasher.hash(u.password) : (row ? s.getRange(row, 4).getValue() : '');
    if (!pwd) throw new Error('Password wajib untuk pengguna baru.');
    const rec = [key, Util.cellSafe(String(u.nama || key), 'nama'), u.role, pwd, aktif];
    if (row) s.getRange(row, 1, 1, 5).setValues([rec]); else s.appendRow(rec);
    this.db.invalidate('USER');
    this.audit.log(me.username, row ? 'UBAH' : 'TAMBAH', 'USER', key, null, { username: key, role: u.role, aktif: aktif });
    return true;
  }
}

/* ====================================================================
 *  6. KEBIJAKAN BISNIS
 * ==================================================================== */
class PeriodGuard {
  constructor(db) { this.db = db; }
  value() { return this.db.setting(LOCK_SETTING); }
  isLocked(tanggal, lockVal) { const l = lockVal !== undefined ? lockVal : this.value(); return Boolean(l && String(tanggal) <= String(l)); }
  assertOpen(tanggal, me, msg, lockVal) {
    if (me.role !== 'ADMIN' && this.isLocked(tanggal, lockVal)) throw new Error(msg || 'Periode sudah ditutup.');
  }
}

class ApprovalPolicy {
  constructor(db) { this.db = db; this._rules = null; }
  rules() { return this._rules || (this._rules = this.db.readSafe('BATAS_WEWENANG').filter(r => r.aktif === 'Aktif')); }
  /** Batas pengeluaran tanpa persetujuan untuk peran/pos ini (null = tanpa batas). */
  limitFor(me, t) {
    if (!me || !t || t.jenis !== 'Pengeluaran') return null;
    let m = null;
    this.rules().forEach(r => {
      if (r.role === me.role && (!r.pos_id || r.pos_id === t.pos_id)) {
        const v = Number(r.maks);
        if (!isNaN(v) && (m === null || v < m)) m = v;
      }
    });
    return m;
  }
  /** Terapkan status persetujuan pada t (old = versi lama bila edit). */
  apply(t, old, me, nom) {
    const lim = this.limitFor(me, t);
    if (lim !== null && nom > lim) {
      const sama = old && old.persetujuan === 'Disetujui' && Number(old.nominal) === nom && old.pos_id === t.pos_id;
      if (!sama) { t.persetujuan = 'Menunggu'; t.disetujui_oleh = ''; t.disetujui_pada = ''; t.catatan_setuju = ''; }
    } else if (old && (old.persetujuan === 'Menunggu' || old.persetujuan === 'Ditolak')) {
      t.persetujuan = '';
    }
  }
}

const TrxInput = {
  /** Ambil hanya kolom yang boleh diisi klien; URL bukti dibersihkan. */
  pick(src) {
    const o = {};
    src = src || {};
    TRX_INPUT_FIELDS.forEach(k => { if (src[k] !== undefined) o[k] = src[k]; });
    if (o.bukti_url !== undefined) o.bukti_url = Util.safeUrl(o.bukti_url);
    return o;
  }
};

/** Melepas tautan trx_id di modul lain saat transaksi kas dihapus. */
class TrxLinkCleaner {
  constructor(db) { this.db = db; }
  unlink(deleted) {
    const set = deleted instanceof Set ? deleted : new Set([...deleted].map(String));
    if (!set.size) return;
    this.db.flush();
    ['DETAIL_PEMBAYARAN', 'ZAKAT_MUZAKKI', 'ZAKAT_PENYALURAN', 'HUTANG', 'CICILAN_HUTANG', 'ASET'].forEach(n => {
      const s = this.db.sheet(n);
      if (!s || s.getLastRow() < 2) return;
      const c = this.db.headers(n).indexOf('trx_id');
      if (c < 0) return;
      const rg = s.getRange(2, c + 1, s.getLastRow() - 1, 1), vals = rg.getValues();
      let changed = false;
      for (let i = 0; i < vals.length; i++) { if (vals[i][0] !== '' && set.has(String(vals[i][0]))) { vals[i][0] = ''; changed = true; } }
      if (changed) { rg.setValues(vals); this.db.invalidate(n); }
    });
  }
}

/* ====================================================================
 *  7. LAYANAN
 * ==================================================================== */
class TransaksiService {
  constructor(db, audit, approvals, guard, links) {
    this.db = db; this.audit = audit; this.approvals = approvals; this.guard = guard; this.links = links;
  }
  _posIds() { return new Set(this.db.read('MASTER_POS_DANA').map(p => String(p.id))); }
  _assertValid(t, nom, posIds) {
    if (!Util.isDate(t.tanggal) || !isFinite(nom) || !(nom > 0) || !posIds.has(String(t.pos_id)) || !['Pemasukan', 'Pengeluaran'].includes(t.jenis)) {
      throw new Error('Tanggal, pos dana, jenis, dan nominal (>0) wajib diisi dengan benar.');
    }
  }
  _stampNew(t, me) {
    if (!t.id) t.id = this.db.nextId('TRANSAKSI');
    const seq = ('00000' + (String(t.id).split('-')[1] || '0')).slice(-5);
    t.no_bukti = t.no_bukti || ('SABS/' + String(t.tanggal).slice(0, 4) + '/' + seq);
    t.petugas = me.nama;
    t.oleh = me.username;
    t.verifikasi = t.verifikasi || 'Belum';
  }

  /** Simpan satu transaksi (input sudah dibersihkan TrxInput.pick untuk jalur klien). */
  save(src, me) {
    const t = Object.assign({}, src), nom = Number(t.nominal);
    this._assertValid(t, nom, this._posIds());
    const lockVal = this.guard.value();
    this.guard.assertOpen(t.tanggal, me, 'Periode sudah ditutup. Hubungi ADMIN.', lockVal);
    let old = null;
    if (t.id) {
      const rw = this.db.findRow('TRANSAKSI', t.id);
      old = rw ? this.db.readRow('TRANSAKSI', rw) : null;
      if (old && old.transfer_id) throw new Error('Transaksi transfer tidak dapat diedit di sini. Hapus transfer lalu buat ulang.');
      if (old) this.guard.assertOpen(old.tanggal, me, 'Periode transaksi lama sudah ditutup.', lockVal);
    }
    if (!old) { delete t.id; this._stampNew(t, me); }
    t.nominal = nom;
    this.approvals.apply(t, old, me, nom);
    return this.db.upsert('TRANSAKSI', t, me.username);
  }

  /** Simpan banyak: validasi semua dulu (atomik), lalu tulis per blok, audit satu kali. */
  saveBatch(items, me) {
    if (!items.length) return [];
    const lockVal = this.guard.value(), posIds = this._posIds();
    const byId = new Map(this.db.read('TRANSAKSI').map(e => [String(e.id), e]));
    const prepared = items.map((src, i) => {
      const tag = 'Baris ' + (i + 1) + ': ';
      const t = Object.assign({}, src), nom = Number(t.nominal);
      try { this._assertValid(t, nom, posIds); } catch (e) { throw new Error(tag + e.message); }
      this.guard.assertOpen(t.tanggal, me, tag + 'periode sudah ditutup. Hubungi ADMIN.', lockVal);
      let old = null;
      if (t.id && byId.has(String(t.id))) {
        old = byId.get(String(t.id));
        if (old.transfer_id) throw new Error(tag + 'transaksi transfer tidak dapat diedit di sini.');
        this.guard.assertOpen(old.tanggal, me, tag + 'periode transaksi lama sudah ditutup.', lockVal);
      } else { delete t.id; this._stampNew(t, me); }
      t.nominal = nom;
      this.approvals.apply(t, old, me, nom);
      return t;
    });
    return this.db.deferred(() => prepared.map(t => this.db.upsert('TRANSAKSI', t, me.username)));
  }

  /** Ubah kolom tertentu pada banyak transaksi. items = [{ id, set: { kolom: nilai } }] */
  updateBatch(items, me) {
    items = Array.isArray(items) ? items : [];
    if (!items.length) return [];
    const byId = new Map(this.db.read('TRANSAKSI').map(t => [String(t.id), t])), posIds = this._posIds();
    const merged = items.map(it => {
      const old = byId.get(String(it.id));
      if (!old) throw new Error('Transaksi ' + it.id + ' tidak ditemukan.');
      if (old.transfer_id) throw new Error('Transaksi transfer tidak dapat diubah massal.');
      const patch = {};
      EDITABLE_TRX.forEach(k => { if (it.set && it.set[k] !== undefined) patch[k] = String(it.set[k]); });
      if (patch.verifikasi !== undefined && ['Belum', 'Terverifikasi'].indexOf(patch.verifikasi) < 0) throw new Error('Status verifikasi tidak valid.');
      if (patch.metode !== undefined && ['CASH', 'TRANSFER', ''].indexOf(patch.metode) < 0) throw new Error('Metode tidak valid.');
      if (patch.pos_id !== undefined && !posIds.has(patch.pos_id)) throw new Error('Pos dana tidak valid.');
      if (patch.tanggal !== undefined && !Util.isDate(patch.tanggal)) throw new Error('Format tanggal tidak valid.');
      return Object.assign({}, old, patch);
    });
    return this.saveBatch(merged, me);
  }

  /** Impor CSV: ganda dilewati, bermasalah dilaporkan, sisanya disimpan sekali jalan. */
  importRows(p, me) {
    const key = t => [t.tanggal, t.pos_id, Number(t.nominal), String(t.uraian || '').trim().toLowerCase()].join('|');
    const seen = new Set(this.db.read('TRANSAKSI').map(key)), posIds = this._posIds(), lockVal = this.guard.value();
    const ok = [], gagal = [];
    let dup = 0;
    (p.rows || []).slice(0, 200).forEach((r, i) => {
      const t = TrxInput.pick(r);
      delete t.id; delete t.no_bukti;
      try { this._assertValid(t, Number(t.nominal), posIds); } catch (e) { gagal.push((i + 1) + ': tanggal, pos, jenis, nominal wajib'); return; }
      if (me.role !== 'ADMIN' && this.guard.isLocked(t.tanggal, lockVal)) { gagal.push((i + 1) + ': periode sudah ditutup'); return; }
      if (seen.has(key(t))) { dup++; return; }
      seen.add(key(t));
      ok.push(t);
    });
    if (ok.length) this.saveBatch(ok, me);
    return { ok: ok.length, dup: dup, gagal: gagal };
  }

  remove(id, me) {
    const row = this.db.findRow('TRANSAKSI', id);
    if (!row) return true;
    const t = this.db.readRow('TRANSAKSI', row);
    this.guard.assertOpen(t.tanggal, me, 'Periode sudah ditutup.');
    if (t.transfer_id) {
      const legIds = this.db.read('TRANSAKSI').filter(x => x.transfer_id === t.transfer_id).map(x => x.id);
      this.db.removeMany('TRANSAKSI', legIds, me.username);
      this.db.remove('TRANSFER_ANTAR_KAS', t.transfer_id, me.username);
      return true;
    }
    this.links.unlink(new Set([String(id)]));
    this.db.remove('TRANSAKSI', id, me.username);
    return true;
  }
  /** Hapus transaksi kas yang tertaut modul lain, tetap menghormati penguncian periode. */
  removeLinked(id, me) {
    if (!id) return;
    const row = this.db.findRow('TRANSAKSI', id);
    if (!row) return;
    this.guard.assertOpen(this.db.readRow('TRANSAKSI', row).tanggal, me, 'Periode transaksi kas terkait sudah ditutup.');
    this.db.remove('TRANSAKSI', id, me.username);
  }

  removeBatch(ids, me) {
    ids = [...new Set((Array.isArray(ids) ? ids : []).map(String))];     // dedupe: id ganda = hapus baris yang salah
    if (!ids.length) return { deleted: [], skipped: [] };
    const s = this.db.sheet('TRANSAKSI');
    if (!s || s.getLastRow() < 2) return { deleted: [], skipped: ids.map(id => ({ id: id, alasan: 'Tidak ditemukan' })) };
    const lockVal = this.guard.value(), idx = this.db.idIndex('TRANSAKSI');
    const byId = new Map(this.db.read('TRANSAKSI').map(t => [String(t.id), t]));
    const deleted = [], skipped = [], rows = [];
    ids.forEach(id => {
      const t = byId.get(id), row = idx.get(id);
      if (!t || !row) { skipped.push({ id: id, alasan: 'Tidak ditemukan' }); return; }
      if (t.transfer_id) { skipped.push({ id: id, alasan: 'Transfer: hapus satu per satu' }); return; }
      if (me.role !== 'ADMIN' && this.guard.isLocked(t.tanggal, lockVal)) { skipped.push({ id: id, alasan: 'Periode sudah ditutup' }); return; }
      rows.push(row); deleted.push(id);
    });
    if (!deleted.length) return { deleted: deleted, skipped: skipped };
    this.links.unlink(new Set(deleted));
    this.db.deleteRows('TRANSAKSI', rows);
    deleted.forEach(id => this.audit.log(me.username, 'HAPUS', 'TRANSAKSI', id, byId.get(id), null));
    return { deleted: deleted, skipped: skipped };
  }

  transfer(p, me) {
    const nom = Number(p.nominal), pos = this._posIds();
    if (!isFinite(nom) || !(nom > 0) || !pos.has(String(p.dari)) || !pos.has(String(p.ke)) || p.dari === p.ke || !Util.isDate(p.tanggal)) {
      throw new Error('Data transfer tidak valid.');
    }
    this.guard.assertOpen(p.tanggal, me, 'Periode sudah ditutup.');
    const nama = id => (this.db.read('MASTER_POS_DANA').find(x => x.id === id) || {}).nama || id;   // nama dari master, bukan dari klien
    const ket = String(p.keterangan || '').slice(0, 300), tid = this.db.nextId('TRANSFER_ANTAR_KAS');
    const base = { tanggal: p.tanggal, kategori: 'Transfer Antar Pos', nominal: nom, metode: '', keterangan: ket, verifikasi: 'Terverifikasi', petugas: me.nama, oleh: me.username, ref_type: 'TRANSFER', transfer_id: tid };
    const legOut = Object.assign({}, base, { jenis: 'Transfer Keluar', pos_id: p.dari, uraian: 'Transfer ke ' + nama(p.ke) });
    const legIn = Object.assign({}, base, { jenis: 'Transfer Masuk', pos_id: p.ke, uraian: 'Transfer dari ' + nama(p.dari) });
    this._stampNew(legOut, me);
    this._stampNew(legIn, me);
    return this.db.deferred(() => {
      this.db.upsert('TRANSFER_ANTAR_KAS', { id: tid, tanggal: p.tanggal, dari_pos: p.dari, ke_pos: p.ke, nominal: nom, keterangan: ket, petugas: me.nama }, me.username);
      const a = this.db.upsert('TRANSAKSI', legOut, me.username);
      const b = this.db.upsert('TRANSAKSI', legIn, me.username);
      return { tid: tid, a: a.id, b: b.id };
    });
  }

  /** Persetujuan transaksi di atas batas. Pembuat tidak boleh menyetujui inputnya sendiri. */
  decide(p, me) {
    if (!APPROVER_ROLES.includes(me.role)) throw new Error('Hanya ADMIN atau PENGURUS yang dapat memutuskan persetujuan.');
    const row = this.db.findRow('TRANSAKSI', p.id), t = row ? this.db.readRow('TRANSAKSI', row) : null;
    if (!t || t.persetujuan !== 'Menunggu') throw new Error('Transaksi tidak sedang menunggu persetujuan.');
    if (t.oleh && t.oleh === me.username) throw new Error('Anda tidak dapat memutuskan transaksi yang Anda input sendiri.');
    const ok = p.keputusan === 'Disetujui';
    if (!ok && !String(p.catatan || '').trim()) throw new Error('Alasan penolakan wajib diisi.');
    return this.db.upsert('TRANSAKSI', { id: t.id, persetujuan: ok ? 'Disetujui' : 'Ditolak', disetujui_oleh: me.nama, disetujui_pada: Util.now(), catatan_setuju: String(p.catatan || '').slice(0, 500) }, me.username);
  }
}

/** Pembelaan (infaq): satu setoran = satu detail + otomatis ke buku kas. */
class PembelaanService {
  constructor(db, guard) { this.db = db; this.guard = guard; }
  save(p, me) {
    if (!p || !/^\d{4}-(0[1-9]|1[0-2])$/.test(String(p.periode)) || !Array.isArray(p.items)) throw new Error('Data setoran tidak valid.');
    const db = this.db, lockVal = this.guard.value();
    this.guard.assertOpen(Util.lastDayOfMonth(p.periode), me, 'Periode ' + p.periode + ' sudah ditutup.', lockVal);
    const ctx = {
      jenisMap: new Map(db.read('MASTER_JENIS_BAYAR').map(j => [String(j.kode), j])),
      payerMap: new Map(db.read('MASTER_PEMBAYAR').map(x => [String(x.id), x])),
      detailMap: new Map(),
      trxMap: new Map(db.read('TRANSAKSI').map(t => [String(t.id), t])),
      today: Util.today(), rmTrx: [], rmDet: []
    };
    db.read('DETAIL_PEMBAYARAN').forEach(d => ctx.detailMap.set(d.periode + '|' + d.pembayar_id + '|' + d.jenis, d));
    this._validate(p, ctx, me, lockVal);       // periksa semua baris dulu supaya tidak ada simpanan setengah jalan
    let n = 0;
    db.deferred(() => {
      p.items.forEach(it => { n += this._apply(p, it, ctx, me); });
      db.removeMany('TRANSAKSI', ctx.rmTrx, me.username);
      db.removeMany('DETAIL_PEMBAYARAN', ctx.rmDet, me.username);
    });
    return n;
  }
  _validate(p, ctx, me, lockVal) {
    p.items.forEach(it => {
      if (!ctx.jenisMap.has(String(it.jenis))) throw new Error('Jenis setoran tidak dikenal: ' + it.jenis);
      const nom = Number(it.nominal);
      if (!isFinite(nom) || nom < 0) throw new Error('Nominal setoran tidak valid.');
      if (it.tanggal_bayar && !Util.isDate(it.tanggal_bayar)) throw new Error('Format tanggal setor tidak valid.');
      const d = ctx.detailMap.get(p.periode + '|' + it.pembayar_id + '|' + it.jenis);
      if (!d && nom > 0 && !ctx.payerMap.has(String(it.pembayar_id))) throw new Error('Penyetor tidak ditemukan.');
      if (me.role !== 'ADMIN') {
        const lama = d && d.trx_id ? ctx.trxMap.get(String(d.trx_id)) : null;
        const tglBaru = it.tanggal_bayar && !(d && d.tanggal_bayar === it.tanggal_bayar) && this.guard.isLocked(it.tanggal_bayar, lockVal);
        if ((lama && this.guard.isLocked(lama.tanggal, lockVal)) || tglBaru) throw new Error('Tanggal transaksi kas berada di periode yang sudah ditutup.');
      }
    });
  }
  _apply(p, it, ctx, me) {
    const db = this.db, user = me.username;
    const nom = Number(it.nominal) || 0, key = p.periode + '|' + it.pembayar_id + '|' + it.jenis, d = ctx.detailMap.get(key);
    if (!d && nom <= 0) return 0;
    if (nom <= 0) {                                   // nominal 0 = hapus setoran beserta catatan kasnya
      if (d.trx_id) ctx.rmTrx.push(d.trx_id);
      ctx.rmDet.push(d.id);
      ctx.detailMap.delete(key);
      return 1;
    }
    const jn = ctx.jenisMap.get(String(it.jenis)), py = ctx.payerMap.get(String(it.pembayar_id));
    const migrated = d && d.sumber === 'migrasi';
    const trxLama = d && d.trx_id ? ctx.trxMap.get(String(d.trx_id)) : null;
    const tgl = it.tanggal_bayar || (d && d.tanggal_bayar) || (trxLama && trxLama.tanggal) || ctx.today;   // jangan geser tanggal kas lama ke hari ini
    const bukti = it.bukti_url !== undefined ? Util.safeUrl(it.bukti_url) : (d ? d.bukti_url || '' : '');
    const saved = db.upsert('DETAIL_PEMBAYARAN', {
      id: d ? d.id : undefined, periode: p.periode, pembayar_id: it.pembayar_id, jenis: it.jenis, nominal: nom,
      metode: it.metode || '', tanggal_bayar: it.tanggal_bayar || (d ? d.tanggal_bayar : ''), keterangan: it.keterangan || '',
      sumber: d ? d.sumber : 'app',
      penerima: it.penerima !== undefined ? it.penerima : (d && d.penerima ? d.penerima : me.nama),
      verifikasi: it.verifikasi || (d && d.verifikasi) || 'Terverifikasi',
      bukti_url: bukti, extra: it.extra !== undefined ? it.extra : (d ? d.extra || '' : '')
    }, user);
    ctx.detailMap.set(key, saved);
    if (!migrated && jn && jn.pos_id) {
      const tx = {
        id: saved.trx_id || undefined, tanggal: tgl, jenis: 'Pemasukan', pos_id: jn.pos_id, kategori: 'Infaq Rutin',
        uraian: jn.nama + ' ' + p.periode + ' - ' + (py ? py.nama : ''), nominal: nom, metode: it.metode || '',
        sumber: py ? py.nama : '', verifikasi: saved.verifikasi, bukti_url: saved.bukti_url || '', petugas: me.nama, oleh: me.username,
        ref_type: 'DETAIL', ref_id: saved.id
      };
      if (!tx.id) tx.no_bukti = 'IR/' + p.periode + '/' + saved.id.split('-')[1];
      const st = db.upsert('TRANSAKSI', tx, user);
      if (st.id !== saved.trx_id) ctx.detailMap.set(key, db.upsert('DETAIL_PEMBAYARAN', { id: saved.id, trx_id: st.id }, user, { skipAudit: true }));
    }
    return 1;
  }
}

/** Hutang (lembaga berutang: uang masuk) & piutang (lembaga meminjamkan: uang keluar). */
class HutangService {
  constructor(db, trx, guard) { this.db = db; this.trx = trx; this.guard = guard; }
  sisa(id) {
    const h = this.db.readSafe('HUTANG').find(x => x.id === id);
    const paid = Util.sum(this.db.readSafe('CICILAN_HUTANG').filter(c => c.hutang_id === id), c => c.nominal);
    return h ? Number(h.pokok) - paid : 0;
  }
  _post(h, jenisTrx, nom, tgl, uraian, refType, refId, trxId, me) {
    return this.trx.save({ id: trxId || undefined, tanggal: tgl, jenis: jenisTrx, pos_id: h.pos_id, kategori: 'Hutang Piutang', uraian: uraian,
      nominal: nom, metode: '', sumber: h.pihak, verifikasi: 'Terverifikasi', ref_type: refType, ref_id: refId }, me).id;
  }
  save(p, me) {
    const nom = Number(p.pokok);
    if (!['Hutang', 'Piutang'].includes(p.jenis) || !String(p.pihak || '').trim() || !Util.isDate(p.tanggal) || !isFinite(nom) || !(nom > 0)) {
      throw new Error('Jenis, pihak, tanggal, dan nominal (>0) wajib diisi.');
    }
    this.guard.assertOpen(p.tanggal, me, 'Periode sudah ditutup.');
    const old = p.id ? this.db.readSafe('HUTANG').find(x => x.id === p.id) : null;
    if (old) {
      const paid = Number(old.pokok) - this.sisa(old.id);
      if (nom < paid) throw new Error('Pokok tidak boleh lebih kecil dari yang sudah dibayar.');
      if (old.pos_id && old.pos_id !== (p.pos_id || '')) throw new Error('Pos kas tidak dapat diubah. Hapus lalu buat ulang.');
      if (old.jenis !== p.jenis) throw new Error('Jenis tidak dapat diubah. Hapus lalu buat ulang.');
    }
    const h = { id: old ? old.id : Util.newId('HTG'), jenis: p.jenis, pihak: String(p.pihak).trim(), tanggal: p.tanggal,
      jatuh_tempo: p.jatuh_tempo || '', pokok: nom, pos_id: p.pos_id || '', keterangan: p.keterangan || '', trx_id: old ? old.trx_id : '' };
    if (h.pos_id) h.trx_id = this._post(h, h.jenis === 'Hutang' ? 'Pemasukan' : 'Pengeluaran', nom, h.tanggal, h.jenis + ' ' + h.pihak, 'HUTANG', h.id, h.trx_id, me);
    return this.db.upsert('HUTANG', h, me.username);
  }
  pay(p, me) {
    const h = this.db.readSafe('HUTANG').find(x => x.id === p.hutang_id);
    if (!h) throw new Error('Data tidak ditemukan.');
    const nom = Number(p.nominal), sisa = this.sisa(h.id);
    if (!isFinite(nom) || !(nom > 0) || !Util.isDate(p.tanggal)) throw new Error('Tanggal dan nominal wajib diisi.');
    this.guard.assertOpen(p.tanggal, me, 'Periode sudah ditutup.');
    if (nom > sisa) throw new Error('Nominal melebihi sisa (' + sisa + ').');
    const c = { id: Util.newId('CIC'), hutang_id: h.id, tanggal: p.tanggal, nominal: nom, metode: p.metode || '', keterangan: p.keterangan || '', trx_id: '' };
    if (h.pos_id) c.trx_id = this._post(h, h.jenis === 'Hutang' ? 'Pengeluaran' : 'Pemasukan', nom, p.tanggal,
      (h.jenis === 'Hutang' ? 'Bayar hutang ' : 'Terima piutang ') + h.pihak, 'CICILAN', c.id, '', me);
    return this.db.upsert('CICILAN_HUTANG', c, me.username);
  }
  removeInstallment(id, me) {
    const c = this.db.readSafe('CICILAN_HUTANG').find(x => x.id === id);
    if (!c) return true;
    this.guard.assertOpen(c.tanggal, me, 'Periode sudah ditutup.');
    this.trx.removeLinked(c.trx_id, me);
    this.db.remove('CICILAN_HUTANG', id, me.username);
    return true;
  }
  remove(id, me) {
    const h = this.db.readSafe('HUTANG').find(x => x.id === id);
    if (!h) return true;
    const cs = this.db.readSafe('CICILAN_HUTANG').filter(c => c.hutang_id === id), lockVal = this.guard.value();
    if (me.role !== 'ADMIN' && (this.guard.isLocked(h.tanggal, lockVal) || cs.some(c => this.guard.isLocked(c.tanggal, lockVal)))) throw new Error('Periode sudah ditutup.');
    this.db.removeMany('TRANSAKSI', cs.map(c => c.trx_id).concat(h.trx_id).filter(Boolean), me.username);
    this.db.removeMany('CICILAN_HUTANG', cs.map(c => c.id), me.username);
    this.db.removeMany('HUTANG', [id], me.username);
    return true;
  }
}

/** Modul generik: zakat/qurban/shodaqoh, aset, arsip dokumen, serah terima, batas wewenang. */
class ModulService {
  constructor(db, trx) { this.db = db; this.trx = trx; }
  _isZakat(tb) { return tb === 'ZAKAT_MUZAKKI' || tb === 'ZAKAT_PENYALURAN'; }
  _postZakat(table, rec, me) {
    const masuk = table === 'ZAKAT_MUZAKKI', uang = Number(rec.uang) || 0;
    if (rec.pos_id && uang > 0) {
      const nm = masuk ? rec.nama : rec.mustahik;
      return this.trx.save({ id: rec.trx_id || undefined, tanggal: rec.tanggal, jenis: masuk ? 'Pemasukan' : 'Pengeluaran', pos_id: rec.pos_id,
        kategori: 'Zakat Qurban Shodaqoh', uraian: rec.jenis + ' ' + rec.tahun + ' - ' + nm, nominal: uang, metode: rec.metode || '',
        sumber: nm, verifikasi: 'Terverifikasi', ref_type: 'ZAKAT', ref_id: rec.id }, me).id;
    }
    this.trx.removeLinked(rec.trx_id, me);
    return '';
  }
  save(p, me) {
    const tb = p.table, d = Object.assign({}, p.data || {});
    if (!MOD_TABLES.includes(tb)) throw new Error('Tabel tidak valid.');
    if (tb === 'BATAS_WEWENANG') {
      if (me.role !== 'ADMIN') throw new Error('Hanya ADMIN.');
      if (!(Number(d.maks) >= 0)) throw new Error('Batas nominal tidak valid.');
    }
    if (tb === 'ARSIP_DOK') {
      d.url = Util.safeUrl(d.url);
      if (!d.url) throw new Error('Tautan dokumen harus berawalan https://');
    }
    if (!d.id) d.id = this.db.nextId(tb);
    if (this._isZakat(tb)) {
      const old = this.db.read(tb).find(x => x.id === d.id);
      d.trx_id = old ? old.trx_id : '';
      d.trx_id = this._postZakat(tb, d, me);
    }
    return this.db.upsert(tb, d, me.username);
  }
  remove(p, me) {
    const tb = p.table;
    if (!MOD_TABLES.includes(tb)) throw new Error('Tabel tidak valid.');
    if (tb === 'BATAS_WEWENANG' && me.role !== 'ADMIN') throw new Error('Hanya ADMIN.');
    const r = this.db.read(tb).find(x => x.id === p.id);
    if (r && r.trx_id && this._isZakat(tb)) this.trx.removeLinked(r.trx_id, me);   // kini menghormati penguncian periode
    this.db.remove(tb, p.id, me.username);
    return true;
  }
  /** Impor CSV tanpa posting ke kas. trx_id dari CSV diabaikan (mencegah menautkan ke transaksi lain). */
  saveBatch(p, me) {
    const tb = p.table;
    if (!MOD_BATCH_TABLES.includes(tb)) throw new Error('Tabel tidak valid.');
    let ok = 0;
    const gagal = [];
    this.db.deferred(() => {
      (p.rows || []).slice(0, 150).forEach((src, i) => {
        try {
          const r = Object.assign({}, src);
          if (tb !== 'ASET' && (!Util.isDate(r.tanggal) || !(Number(r.beras_kg) > 0 || Number(r.uang) > 0))) throw new Error('tanggal (yyyy-mm-dd) & beras/uang wajib');
          if (tb === 'ASET' && !String(r.nama || '').trim()) throw new Error('nama wajib');
          delete r.id;
          r.trx_id = '';
          this.db.upsert(tb, r, me.username);
          ok++;
        } catch (e) { gagal.push((i + 1) + ': ' + e.message); }
      });
    });
    return { ok: ok, gagal: gagal };
  }
}

/** CRUD tabel master dengan aturan per tabel (data, bukan if-else). */
class MasterService {
  constructor(db) { this.db = db; }
  save(table, data, me) {
    const rule = MASTER_RULES[table];
    if (!rule) throw new Error('Tabel tidak valid.');
    if (!data || typeof data !== 'object') throw new Error('Data tidak valid.');
    const d = Object.assign({}, data), pk = PK[table] || 'id';
    Object.keys(rule.pattern || {}).forEach(k => {
      if (d[k] !== undefined && !rule.pattern[k].test(String(d[k]))) throw new Error('Format kolom ' + k + ' tidak valid.');
    });
    const isNew = !d[pk] || !this.db.findRow(table, d[pk]);
    if (isNew) (rule.required || []).forEach(k => { if (!String(d[k] == null ? '' : d[k]).trim()) throw new Error('Kolom ' + k + ' wajib diisi.'); });
    (rule.numeric || []).forEach(k => {
      if (d[k] === undefined || d[k] === '') return;
      const v = Number(d[k]);
      if (!isFinite(v)) throw new Error('Kolom ' + k + ' harus berupa angka.');
      d[k] = v;
    });
    return this.db.upsert(table, d, me.username);
  }
  remove(table, id, me) {
    if (!['MASTER_POS_DANA', 'MASTER_KATEGORI', 'MASTER_PEMBAYAR'].includes(table)) throw new Error('Tabel tidak valid.');
    if (table === 'MASTER_POS_DANA' && this.db.read('TRANSAKSI').some(t => t.pos_id === id)) throw new Error('Pos dana sudah memiliki transaksi. Nonaktifkan saja.');
    if (table === 'MASTER_PEMBAYAR' && this.db.read('DETAIL_PEMBAYARAN').some(t => t.pembayar_id === id)) throw new Error('Penyetor punya riwayat. Nonaktifkan saja.');
    this.db.remove(table, id, me.username);
    return true;
  }
}

class FileService {
  constructor(db, audit) { this.db = db; this.audit = audit; }
  _root() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER')); }
  upload(p, me) {
    if (!MIME_BUKTI.includes(p.mime)) throw new Error('Jenis file tidak didukung (hanya foto atau PDF).');
    if (String(p.base64 || '').length > 9e6) throw new Error('File terlalu besar (maks 6 MB).');
    const blob = Utilities.newBlob(Utilities.base64Decode(p.base64), p.mime, Util.cleanName(p.name, 'bukti'));
    const f = this._root().createFile(blob);
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    this.audit.log(me.username, 'UPLOAD', 'BUKTI', f.getId(), null, { name: p.name });
    return f.getUrl();
  }
  uploadDok(p, me) {
    if (!MIME_DOK.includes(p.mime)) throw new Error('Jenis file tidak didukung.');
    if (String(p.base64 || '').length > 11e6) throw new Error('File terlalu besar (maks 8 MB).');
    const sub = (par, name) => { const it = par.getFoldersByName(name); return it.hasNext() ? it.next() : par.createFolder(name); };
    const tahun = /^\d{4}$/.test(String(p.tahun)) ? String(p.tahun) : Utilities.formatDate(new Date(), TZ, 'yyyy');
    const folder = sub(sub(this._root(), 'Arsip Dokumen'), tahun);
    const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(p.base64), p.mime, Util.cleanName(p.name, 'dokumen')));
    if (this.db.setting('dok_bagikan') !== 'Tidak') f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    this.audit.log(me.username, 'UPLOAD', 'ARSIP_DOK', f.getId(), null, { name: p.name });
    return f.getUrl();
  }
}

class BackupService {
  constructor(db, audit, files) { this.db = db; this.audit = audit; this.files = files; }
  create(me) {
    const c = DriveApp.getFileById(this.db.ss.getId()).makeCopy('BACKUP SABS FINANCE ' + Util.now(), this.files._root());
    this.audit.log(me.username, 'BACKUP', 'SISTEM', c.getId(), null, null);
    return c.getUrl();
  }
  /** Backup harian; salinan otomatis lebih tua dari retensi_backup_hari dibuang ke tempat sampah. */
  daily() {
    const folder = this.files._root();
    DriveApp.getFileById(this.db.ss.getId()).makeCopy('BACKUP-AUTO SABS FINANCE ' + Util.now(), folder);
    const batas = Date.now() - (Number(this.db.setting('retensi_backup_hari')) || 30) * 864e5;
    const it = folder.searchFiles("title contains 'BACKUP-AUTO SABS FINANCE'");
    while (it.hasNext()) { const f = it.next(); if (f.getDateCreated().getTime() < batas) f.setTrashed(true); }
  }
}

/** Tutup tahun buku: saldo akhir -> saldo awal, transaksi lama diarsipkan. */
class TahunBukuService {
  constructor(db, audit, backup) { this.db = db; this.audit = audit; this.backup = backup; }
  close(p, me) {
    const db = this.db, y = String(p.tahun);
    if (!/^\d{4}$/.test(y)) throw new Error('Tahun tidak valid.');
    if (Number(y) >= Number(Utilities.formatDate(new Date(), TZ, 'yyyy'))) throw new Error('Hanya tahun yang sudah berakhir yang dapat ditutup.');
    const last = db.setting('tahun_tutup');
    if (last && Number(y) !== Number(last) + 1) throw new Error('Tutup tahun secara berurutan. Tahun terakhir ditutup: ' + last + '.');
    const upto = y + '-12-31';
    if (db.read('TRANSAKSI', true).some(t => t.tanggal <= upto && t.persetujuan === 'Menunggu')) throw new Error('Masih ada transaksi menunggu persetujuan pada tahun ' + y + '.');
    db.flush();
    const s = db.sheet('TRANSAKSI'), all = s.getDataRange().getValues(), h = all.shift();
    const iT = h.indexOf('tanggal'), iJ = h.indexOf('jenis'), iP = h.indexOf('pos_id'), iN = h.indexOf('nominal'), iS = h.indexOf('persetujuan'), iId = h.indexOf('id');
    const olds = [], keep = [];
    let maxNum = Number(db.setting('trx_id_base')) || 0;
    all.forEach(r => {
      if (r.every(c => c === '' || c == null)) return;                 // baris kosong murni
      if (r[iId] === '' || r[iId] == null) { keep.push(r); return; }   // baris tanpa id: jangan dibuang
      const n = parseInt(String(r[iId]).split('-')[1], 10);
      if (n > maxNum) maxNum = n;
      (String(convCell_(r[iT], 'tanggal')) <= upto ? olds : keep).push(r);
    });
    const pos = db.read('MASTER_POS_DANA'), known = new Set(pos.map(z => String(z.id))), saldo = {};
    pos.forEach(z => { saldo[z.id] = Number(z.saldo_awal) || 0; });
    olds.forEach(r => {
      if (iS >= 0 && (r[iS] === 'Menunggu' || r[iS] === 'Ditolak')) return;
      if (!known.has(String(r[iP]))) return;                           // tidak membuat "pos hantu"
      const sg = (r[iJ] === 'Pemasukan' || r[iJ] === 'Transfer Masuk') ? 1 : -1;
      saldo[r[iP]] += sg * Number(r[iN]);
    });
    this.backup.create(me);                                             // salinan penuh sebelum arsip
    const safe = rows => rows.map(r => r.map((v, i) => Util.cellSafe(v, h[i])));
    const an = 'ARSIP_TRX_' + y;
    let a = db.sheet(an);
    if (!a) {
      a = db.ss.insertSheet(an);
      a.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
      a.setFrozenRows(1);
      h.forEach((k, i) => { if (TEXT_COLS.includes(k)) a.getRange(2, i + 1, a.getMaxRows() - 1, 1).setNumberFormat('@'); });
      db.sheets[an] = a;
    }
    if (olds.length) {
      const start = a.getLastRow() + 1;
      if (a.getMaxRows() < start + olds.length) a.insertRowsAfter(a.getMaxRows(), olds.length);
      a.getRange(start, 1, olds.length, h.length).setValues(safe(olds));
    }
    const lastR = s.getLastRow();
    if (lastR > 1) s.getRange(2, 1, lastR - 1, h.length).clearContent();
    if (keep.length) s.getRange(2, 1, keep.length, h.length).setValues(safe(keep));
    db.invalidate('TRANSAKSI');
    Object.keys(saldo).forEach(id => db.upsert('MASTER_POS_DANA', { id: id, saldo_awal: saldo[id] }, me.username));
    db.upsert('PENGATURAN', { key: 'tahun_tutup', value: y }, me.username);
    db.upsert('PENGATURAN', { key: LOCK_SETTING, value: upto }, me.username);
    db.upsert('PENGATURAN', { key: 'trx_id_base', value: String(maxNum) }, me.username);
    this.audit.log(me.username, 'TUTUP-TAHUN', 'SISTEM', y, null, { diarsipkan: olds.length, sisa: keep.length });
    return { tahun: y, diarsipkan: olds.length, sisa: keep.length };
  }
}

/** Transaksi berulang dari template (dijalankan pemicu harian). */
class RecurringService {
  constructor(db, trx, audit) { this.db = db; this.trx = trx; this.audit = audit; }
  run() {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const tgl = Util.today(), bln = tgl.slice(0, 7), hari = +tgl.slice(8);
      const sistem = { username: 'sistem', nama: 'Sistem (berulang)', role: 'BENDAHARA' };
      const due = this.db.readSafe('TEMPLATE_TRX').filter(t => t.status !== 'Nonaktif' && t.ulang === 'Bulanan' && Number(t.nominal) > 0 &&
        String(t.terakhir) !== bln && hari >= Math.min(Number(t.tgl_ulang) || 1, 28));
      let n = 0;
      due.forEach(t => {
        try {
          const d = Math.min(Number(t.tgl_ulang) || 1, 28);
          this.trx.saveBatch([{ tanggal: bln + '-' + ('0' + d).slice(-2), jenis: t.jenis, pos_id: t.pos_id, kategori: t.kategori, uraian: t.uraian,
            nominal: Number(t.nominal), metode: t.metode || '', sumber: t.sumber || '', keterangan: 'Otomatis dari template: ' + t.nama, verifikasi: 'Belum' }], sistem);
          this.db.upsert('TEMPLATE_TRX', { id: t.id, terakhir: bln }, 'sistem');
          n++;
        } catch (err) { this.audit.log('sistem', 'GAGAL-BERULANG', 'TEMPLATE_TRX', t.id, null, { error: String(err.message || err) }); }
      });
      return n;
    } finally { this.audit.flush(); lock.releaseLock(); }
  }
}

class SummaryService {
  constructor(db) { this.db = db; }
  sendDaily() {
    const to = String(this.db.setting('email_ringkasan') || '').trim();
    if (!to) return 'Alamat email_ringkasan belum diisi di Pengaturan.';
    const trx = this.db.read('TRANSAKSI', true).filter(t => !t.dihapus);
    const sah = trx.filter(t => t.persetujuan !== 'Menunggu' && t.persetujuan !== 'Ditolak');
    const pos = this.db.read('MASTER_POS_DANA').filter(p => p.status === 'Aktif'), sal = {};
    pos.forEach(p => { sal[p.id] = Number(p.saldo_awal) || 0; });
    sah.forEach(t => { if (t.pos_id in sal) sal[t.pos_id] += (t.jenis === 'Pemasukan' || t.jenis === 'Transfer Masuk' ? 1 : -1) * Number(t.nominal); });
    const hariIni = Util.today(), bln = hariIni.slice(0, 7);
    const sudah = new Set(this.db.read('DETAIL_PEMBAYARAN').filter(d => d.periode === bln).map(d => String(d.pembayar_id)));
    const belumSetor = this.db.read('MASTER_PEMBAYAR').filter(x => x.aktif === 'Aktif' && !sudah.has(String(x.id))).length;
    const batas = Utilities.formatDate(new Date(Date.now() + 7 * 864e5), TZ, 'yyyy-MM-dd');
    const paid = new Map();
    this.db.readSafe('CICILAN_HUTANG').forEach(c => paid.set(c.hutang_id, (paid.get(c.hutang_id) || 0) + Number(c.nominal)));
    const tempo = this.db.readSafe('HUTANG').filter(h => h.jatuh_tempo && h.jatuh_tempo <= batas && Number(h.pokok) - (paid.get(h.id) || 0) > 0).length;
    const baris = ['Ringkasan ' + hariIni, '', 'Saldo per pos dana:']
      .concat(pos.map(p => ' - ' + p.nama + ': ' + Util.rupiah(sal[p.id])))
      .concat([' Total: ' + Util.rupiah(pos.reduce((a, p) => a + sal[p.id], 0)), '',
        'Belum diverifikasi: ' + sah.filter(t => t.verifikasi === 'Belum').length,
        'Menunggu persetujuan: ' + trx.filter(t => t.persetujuan === 'Menunggu').length,
        'Penyetor Pembelaan ' + bln + ' belum menyetor: ' + belumSetor,
        'Hutang/piutang jatuh tempo dalam 7 hari atau lewat: ' + tempo]);
    MailApp.sendEmail(to, 'Ringkasan SABS Finance ' + hariIni, baris.join('\n'));
    return 'Terkirim ke ' + to;
  }
}

/** Satu panggilan memuat semua data. lite=true: tanpa AUDIT_LOG (dipakai setelah simpan / sinkron). */
class SnapshotService {
  constructor(db, audit, pins) { this.db = db; this.audit = audit; this.pins = pins; }
  build(me, lite) {
    const d = { me: me, serverTime: Util.now() };
    TABLES.forEach(t => { d[t] = this.db.read(t, FRESH_ON_BOOTSTRAP.includes(t)); });
    LOADX_TABLES.forEach(n => { d[n] = this.db.readSafe(n); });
    d.hasPin = this.pins.has(me.username);
    if (me.role === 'ADMIN') d.USER = this.db.read('USER').map(u => ({ username: u.username, nama: u.nama, role: u.role, aktif: u.aktif }));
    if (!lite) d.AUDIT_LOG = this.audit.recent(300);
    return d;
  }
  loadExtra(me) {
    const out = { hasPin: this.pins.has(me.username) };
    LOADX_TABLES.forEach(n => { out[n] = this.db.readSafe(n); });
    return out;
  }
}

/** Membuat sheet/kolom/pengaturan. Aman dijalankan berulang. */
class SchemaInstaller {
  constructor(db, hasher) { this.db = db; this.hasher = hasher; }
  setup() {
    this.hasher.ensureSalt();
    const u = this.db.sheet('USER');
    if (u && u.getLastRow() < 2) {
      const rnd = () => Utilities.getUuid().replace(/-/g, '').slice(0, 10), pa = rnd(), pb = rnd();
      u.appendRow(['admin', 'Administrator', 'ADMIN', this.hasher.hash(pa), 'Aktif']);
      u.appendRow(['bendahara', 'Bendahara SABS', 'BENDAHARA', this.hasher.hash(pb), 'Aktif']);
      this.db.invalidate('USER');
      Logger.log('LOGIN AWAL (catat lalu ganti segera) -> admin / ' + pa + '   bendahara / ' + pb);
    }
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('FOLDER')) props.setProperty('FOLDER', DriveApp.createFolder('SABS Finance - Bukti Transaksi').getId());
    this.ensureCols('DETAIL_PEMBAYARAN', ['penerima', 'verifikasi', 'bukti_url', 'extra']);
    this.ensureSettings({ atribut_infaq: '' });
    this.ensurePosIR();
    this.formatTextColumns();
    this.db.invalidate();
    Logger.log('Setup selesai.');
  }
  setupFitur() {
    Object.keys(NEW_SHEETS).forEach(n => {
      if (this.db.ss.getSheetByName(n)) return;
      const h = NEW_SHEETS[n], s = this.db.ss.insertSheet(n);
      s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
      s.setFrozenRows(1);
    });
    this.db.forgetSheets();
    this.db.invalidate();
    this.ensureCols('TRANSAKSI', ['persetujuan', 'oleh', 'disetujui_oleh', 'disetujui_pada', 'catatan_setuju']);
    this.ensureCols('MASTER_POS_DANA', ['imprest']);
    this.ensureCols('TEMPLATE_TRX', ['ulang', 'tgl_ulang', 'terakhir']);
    this.ensureCols('USER', ['pin_hash']);
    this.ensureSettings({
      alamat_lembaga: '', nama_bendahara: '', nama_ketua: '', nama_pengawas: '',
      nilai_tanpa_bukti: '500000', kelipatan_janggal: '3', hari_libur: '', tahun_tutup: '', trx_id_base: '0',
      dok_bagikan: 'Ya', email_ringkasan: '', retensi_backup_hari: '30'
    });
    this.formatTextColumns();
    Logger.log('Setup fitur selesai.');
  }
  formatTextColumns() {
    this.db.ss.getSheets().forEach(s => {
      if (s.getLastRow() < 1 || s.getLastColumn() < 1 || s.getMaxRows() < 2) return;
      s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].forEach((k, i) => {
        if (TEXT_COLS.includes(k)) s.getRange(2, i + 1, s.getMaxRows() - 1, 1).setNumberFormat('@');
      });
    });
  }
  ensureCols(name, cols) {
    const s = this.db.sheet(name);
    if (!s) return;
    const h = this.db.headers(name);
    let changed = false;
    cols.forEach(c => {
      if (!h.includes(c)) { s.getRange(1, s.getLastColumn() + 1).setValue(c).setFontWeight('bold'); h.push(c); changed = true; }
    });
    if (changed) this.db.invalidate(name);
  }
  ensureSettings(def) {
    const s = this.db.sheet('PENGATURAN');
    if (!s) return;
    const cur = this.db.read('PENGATURAN', true);
    let added = false;
    Object.keys(def).forEach(k => { if (!cur.find(x => x.key === k)) { s.appendRow([k, def[k]]); added = true; } });
    if (added) this.db.invalidate('PENGATURAN');
  }
  /** Pos dana IR: terhubung otomatis ke menu Pembelaan (Infaq Rutin). */
  ensurePosIR() {
    let ir = this.db.read('MASTER_POS_DANA').find(p => String(p.nama).toUpperCase().indexOf('INFAQ RUTIN') === 0);
    if (!ir) {
      ir = this.db.upsert('MASTER_POS_DANA', {
        nama: 'INFAQ RUTIN (IR)', saldo_awal: 0, saldo_min: 0, status: 'Aktif',
        keterangan: 'Terhubung otomatis dengan menu Pembelaan (Infaq Rutin)'
      }, 'system');
    }
    const j = this.db.read('MASTER_JENIS_BAYAR').find(x => x.kode === 'IR');
    if (j && !j.pos_id) this.db.upsert('MASTER_JENIS_BAYAR', { kode: 'IR', pos_id: ir.id }, 'system');
    return ir.id;
  }
}

/* ====================================================================
 *  8. CONTAINER (satu tempat merangkai dependensi)
 * ==================================================================== */
class Container {
  constructor() {
    this.audit = new AuditLog(() => SpreadsheetApp.getActive().getSheetByName('AUDIT_LOG'));
    this.db = new SheetDb(this.audit);
    this.hasher = new PasswordHasher();
    this.sessions = new SessionStore();
    this.auth = new AuthService(this.db, this.hasher, this.sessions, this.audit);
    this.pins = new PinService(this.db, this.hasher, this.audit);
    this.users = new UserService(this.db, this.hasher, this.audit);
    this.guard = new PeriodGuard(this.db);
    this.approvals = new ApprovalPolicy(this.db);
    this.links = new TrxLinkCleaner(this.db);
    this.trx = new TransaksiService(this.db, this.audit, this.approvals, this.guard, this.links);
    this.payments = new PembelaanService(this.db, this.guard);
    this.hutang = new HutangService(this.db, this.trx, this.guard);
    this.modul = new ModulService(this.db, this.trx);
    this.master = new MasterService(this.db);
    this.files = new FileService(this.db, this.audit);
    this.backup = new BackupService(this.db, this.audit, this.files);
    this.tahun = new TahunBukuService(this.db, this.audit, this.backup);
    this.recurring = new RecurringService(this.db, this.trx, this.audit);
    this.summary = new SummaryService(this.db);
    this.snapshot = new SnapshotService(this.db, this.audit, this.pins);
    this.installer = new SchemaInstaller(this.db, this.hasher);
  }
}
let _container = null;
function C_() { return _container || (_container = new Container()); }

/* ====================================================================
 *  9. ROUTER (tabel aksi: tambah entri = tambah fitur, router tidak diubah)
 *     roles : peran yang boleh   lock : true = jalankan di bawah LockService
 * ==================================================================== */
const batchItems_ = p => (Array.isArray(p && p.items) ? p.items : []);
const idOf_ = p => String((p && p.id) || '');

const API_ACTIONS = {
  ping: { roles: ANY_ROLE, run: () => true },
  logout: { roles: ANY_ROLE, run: (c, p, me, token) => { c.sessions.destroy(token); return true; } },
  bootstrap: { roles: ANY_ROLE, run: (c, p, me) => { if (p && p.fresh) c.db.invalidate(); return c.snapshot.build(me, false); } },
  refresh: { roles: ANY_ROLE, run: (c, p, me) => c.snapshot.build(me, true) },   // muat ulang ringan tanpa AUDIT_LOG

  saveTrx: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.save(TrxInput.pick(p), me) },
  saveTrxBatch: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.saveBatch(batchItems_(p).map(i => TrxInput.pick(i)), me) },
  updateTrxBatch: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.updateBatch(p.items, me) },
  deleteTrx: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.remove(idOf_(p), me) },
  deleteTrxBatch: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.removeBatch(p.ids, me) },
  transfer: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.transfer(p, me) },
  savePayments: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.payments.save(p, me) },
  save: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.master.save(p.table, p.data, me) },
  delete: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.master.remove(p.table, p.id, me) },
  upload: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.files.upload(p, me) },

  setSetting: { roles: ADMIN_ONLY, lock: true, run: (c, p, me) => c.db.upsert('PENGATURAN', { key: String(p.key || ''), value: p.value }, me.username) },
  saveUser: { roles: ADMIN_ONLY, lock: true, run: (c, p, me) => c.users.save(p, me) },
  backup: { roles: ADMIN_ONLY, lock: true, run: (c, p, me) => c.backup.create(me) }
};

const APIX_ACTIONS = {
  setPin: { roles: ANY_ROLE, lock: true, run: (c, p, me) => c.pins.change('setPin', p, me) },
  clearPin: { roles: ANY_ROLE, lock: true, run: (c, p, me) => c.pins.change('clearPin', p, me) },
  loadX: { roles: ANY_ROLE, run: (c, p, me) => c.snapshot.loadExtra(me) },

  setujuiTrx: { roles: APPROVER_ROLES, lock: true, run: (c, p, me) => c.trx.decide(p, me) },
  saveHutang: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.hutang.save(p, me) },
  delHutang: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.hutang.remove(idOf_(p), me) },
  bayarHutang: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.hutang.pay(p, me) },
  delCicilan: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.hutang.removeInstallment(idOf_(p), me) },
  saveTpl: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.db.upsert('TEMPLATE_TRX', Object.assign({}, p, { terakhir: undefined }), me.username) },
  delTpl: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.db.remove('TEMPLATE_TRX', idOf_(p), me.username) && true },
  importTrx: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.trx.importRows(p, me) },
  saveMod: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.modul.save(p, me) },
  delMod: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.modul.remove(p, me) },
  saveModBatch: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.modul.saveBatch(p, me) },
  uploadDok: { roles: WRITE_ROLES, lock: true, run: (c, p, me) => c.files.uploadDok(p, me) },
  tutupTahun: { roles: ADMIN_ONLY, lock: true, run: (c, p, me) => c.tahun.close(p, me) }
};

function denyMessage_(spec) {
  if (spec.roles === ADMIN_ONLY) return 'Hanya ADMIN.';
  if (spec.roles === APPROVER_ROLES) return 'Hanya ADMIN atau PENGURUS yang dapat memutuskan persetujuan.';
  return 'Akses ditolak: peran Anda hanya dapat melihat data.';
}

function runAction_(registry, token, action, p) {
  const c = C_(), me = c.auth.authenticate(token);
  if (!Object.prototype.hasOwnProperty.call(registry, action)) throw new Error('Aksi tidak dikenal: ' + action);
  const spec = registry[action];
  if (!spec.roles.includes(me.role)) throw new Error(denyMessage_(spec));
  p = p || {};
  if (!spec.lock) {
    try { return spec.run(c, p, me, token); } finally { c.audit.flush(); }
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(LOCK_WAIT_MS); } catch (e) { throw new Error('Server sedang sibuk. Coba lagi sebentar lagi.'); }
  try { return spec.run(c, p, me, token); }
  finally { c.audit.flush(); lock.releaseLock(); }
}

/* ====================================================================
 *  10. TITIK MASUK (tipis; tidak berisi logika)
 *     Fungsi tanpa akhiran "_" dapat dipanggil dari browser lewat google.script.run.
 * ==================================================================== */
function login(username, password) { return C_().auth.login(username, password); }
function loginPin(username, pin) { return C_().auth.loginPin(username, pin); }
function api(token, action, p) { return runAction_(API_ACTIONS, token, action, p); }
function apiX(token, action, p) { return runAction_(APIX_ACTIONS, token, action, p); }

/** Penjaga: hanya pemilik skrip (Run dari editor) atau pemicu waktu asli. */
function ownerOnly_(e) {
  if (e && e.triggerUid && ScriptApp.getProjectTriggers().some(t => t.getUniqueId() === String(e.triggerUid))) return;
  const aktif = Session.getActiveUser().getEmail();
  if (aktif && aktif === Session.getEffectiveUser().getEmail()) return;
  throw new Error('Akses ditolak.');
}

function setup() { ownerOnly_(); const c = C_(); c.installer.setup(); c.audit.flush(); }
function setupFitur() { ownerOnly_(); const c = C_(); c.installer.setupFitur(); c.audit.flush(); }
function setupFitur2() { setupFitur(); }
function setupSemua() { ownerOnly_(); setup(); setupFitur(); }
function tambahPosIR() { ownerOnly_(); const c = C_(), id = c.installer.ensurePosIR(); c.audit.flush(); return id; }

/** Pasang jadwal harian: backup 02.00, transaksi berulang 06.00, ringkasan email 07.00. */
function pasangJadwal() {
  ownerOnly_();
  const pakai = ['backupHarian', 'jalankanTransaksiBerulang', 'kirimRingkasanHarian'];
  ScriptApp.getProjectTriggers().filter(t => pakai.includes(t.getHandlerFunction())).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('backupHarian').timeBased().everyDays(1).atHour(2).create();
  ScriptApp.newTrigger('jalankanTransaksiBerulang').timeBased().everyDays(1).atHour(6).create();
  ScriptApp.newTrigger('kirimRingkasanHarian').timeBased().everyDays(1).atHour(7).create();
}
function pasangBackupOtomatis() { pasangJadwal(); }

function backupHarian(e) { ownerOnly_(e); C_().backup.daily(); }
function jalankanTransaksiBerulang(e) { ownerOnly_(e); return C_().recurring.run(); }
function kirimRingkasanHarian(e) { ownerOnly_(e); return C_().summary.sendDaily(); }

/** Catatan: ALLOWALL memungkinkan di-embed (mis. Google Sites) tetapi membuka risiko clickjacking. Ganti ke DEFAULT bila tidak di-embed. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SABS Finance')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/**
 * Endpoint POST untuk klien PWA/APK. Setelan deployment: Execute as = Me, Who has access = Anyone.
 * Keamanan dijaga token login; hanya 4 fungsi (daftar putih, hanya properti milik sendiri).
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const ALLOWED = { login: login, loginPin: loginPin, api: api, apiX: apiX };
    if (!Object.prototype.hasOwnProperty.call(ALLOWED, req.fn)) throw new Error('Fungsi tidak dikenal.');
    const r = ALLOWED[req.fn].apply(null, Array.isArray(req.args) ? req.args : []);
    out = { ok: true, result: r === undefined ? null : r };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err).replace(/^Error:\s*/, '') };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
