// Server Gudang GPA: Cloudflare Worker + satu Durable Object berisi SQLite.
import { DurableObject } from 'cloudflare:workers';
import { Salah, PERAN, bacaBatas, bacaNama, bacaQty, bacaTanggal, bulat, sekarang, teks } from '../public/inti.js';

const SKEMA = `
CREATE TABLE IF NOT EXISTS pengaturan (nama TEXT PRIMARY KEY, isi TEXT NOT NULL) WITHOUT ROWID;
CREATE TABLE IF NOT EXISTS pengguna (id INTEGER PRIMARY KEY, nama TEXT NOT NULL UNIQUE, garam TEXT NOT NULL, sandi TEXT NOT NULL, peran TEXT NOT NULL CHECK (peran IN ('admin','pembaca')));
CREATE TABLE IF NOT EXISTS sesi (tanda TEXT PRIMARY KEY, pengguna INTEGER NOT NULL, habis INTEGER NOT NULL) WITHOUT ROWID;
CREATE TABLE IF NOT EXISTS percobaan (nama TEXT NOT NULL, waktu INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS berkas (impor TEXT NOT NULL, n INTEGER NOT NULL, isi TEXT NOT NULL, PRIMARY KEY (impor, n)) WITHOUT ROWID;
CREATE TABLE IF NOT EXISTS barang (kunci TEXT PRIMARY KEY, nama TEXT NOT NULL, kode TEXT NOT NULL, brand TEXT NOT NULL, part_no TEXT NOT NULL, satuan TEXT NOT NULL) WITHOUT ROWID;
CREATE TABLE IF NOT EXISTS ubahan (kunci TEXT PRIMARY KEY, lokasi TEXT NOT NULL, min REAL, maks REAL) WITHOUT ROWID;
CREATE TABLE IF NOT EXISTS bppb (id INTEGER PRIMARY KEY, nomor TEXT NOT NULL UNIQUE, tanggal TEXT NOT NULL, unit TEXT NOT NULL, penerima TEXT NOT NULL, devisi TEXT NOT NULL,
  keperluan TEXT NOT NULL, storeman TEXT NOT NULL, kunci TEXT NOT NULL UNIQUE, dibuat TEXT NOT NULL, oleh TEXT NOT NULL, batal INTEGER NOT NULL DEFAULT 0, arsip INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS transaksi (id INTEGER PRIMARY KEY, jenis TEXT NOT NULL CHECK (jenis IN ('MASUK','KELUAR')), tanggal TEXT NOT NULL, barang TEXT NOT NULL, nama TEXT NOT NULL, satuan TEXT NOT NULL,
  qty REAL NOT NULL CHECK (qty > 0), no_dok TEXT NOT NULL DEFAULT '', no_po TEXT NOT NULL DEFAULT '', unit TEXT NOT NULL DEFAULT '', penerima TEXT NOT NULL DEFAULT '', devisi TEXT NOT NULL DEFAULT '',
  storeman TEXT NOT NULL DEFAULT '', keperluan TEXT NOT NULL DEFAULT '', catatan TEXT NOT NULL DEFAULT '', bppb_id INTEGER, kunci TEXT UNIQUE, dibuat TEXT NOT NULL, oleh TEXT NOT NULL, batal INTEGER NOT NULL DEFAULT 0);
CREATE INDEX IF NOT EXISTS ix_t_barang ON transaksi(barang);
CREATE INDEX IF NOT EXISTS ix_t_bppb ON transaksi(bppb_id);`;
const SESI = 12 * 3600e3, JENDELA = 15 * 60e3, MAKS_GAGAL = 10, KODE_MIN = 12, BAGIAN = 1_500_000;
const UUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;

const hex = b => [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, '0')).join('');
const acak = () => hex(crypto.getRandomValues(new Uint8Array(32)));
const sidik = async s => hex(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)));
/** Dua sidik dibandingkan tanpa berhenti di huruf pertama yang berbeda. */
const sama = (a, b) => { let d = a.length ^ b.length; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i % (b.length || 1)); return d === 0; };
const jawab = (o, status = 200, kepala = {}) => new Response(typeof o === 'string' ? o : JSON.stringify(o), { status, headers: { 'Content-Type': typeof o === 'string' ? 'text/plain' : 'application/json', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...kepala } });
const kue = (isi, umur) => ({ 'Set-Cookie': `__Host-sesi=${isi}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=${umur}` });

export default {
  async fetch(req, env) {
    const url = new URL(req.url);
    if (!url.pathname.startsWith('/api/')) return new Response('Halaman tidak ditemukan', { status: 404 });
    // Permintaan yang mengubah data hanya diterima dari situs ini sendiri.
    if (req.method !== 'GET' && req.headers.get('Origin') !== url.origin) return jawab({ salah: 'Permintaan ditolak.' }, 403);
    return env.GUDANG.get(env.GUDANG.idFromName('utama'), { locationHint: 'apac' }).fetch(req);
  },
};

// peran minimal tiap alamat. Alamat yang tidak ada di sini ditolak.
const RUTE = {
  'GET /api/saya': [null, 'saya'], 'POST /api/login': [null, 'login'], 'POST /api/admin': [null, 'aturAdmin'], 'POST /api/logout': [null, 'logout'],
  'GET /api/data': ['pembaca', 'data'], 'GET /api/excel': ['pembaca', 'excel'],
  'POST /api/bppb': ['admin', 'bppb'], 'POST /api/bppb/batal': ['admin', 'bppbBatal'], 'POST /api/masuk': ['admin', 'masuk'], 'POST /api/masuk/batal': ['admin', 'masukBatal'],
  'POST /api/barang': ['admin', 'barangBaru'], 'POST /api/barang/ubah': ['admin', 'barangUbah'], 'POST /api/impor/bagian': ['admin', 'imporBagian'], 'POST /api/impor': ['admin', 'impor'],
  'GET /api/pengguna': ['admin', 'pengguna'], 'POST /api/pengguna': ['admin', 'penggunaBaru'], 'POST /api/pengguna/sandi': ['admin', 'penggunaSandi'], 'POST /api/pengguna/hapus': ['admin', 'penggunaHapus'],
};

export class Gudang extends DurableObject {
  constructor(ctx, env) {
    super(ctx, env);
    this.sql = ctx.storage.sql;
    this.sql.exec(SKEMA);
  }
  semua(q, ...p) { return this.sql.exec(q, ...p).toArray(); }
  satu(q, ...p) { return this.semua(q, ...p)[0]; }
  atur(nama) { return this.satu('SELECT isi FROM pengaturan WHERE nama = ?', nama)?.isi ?? null; }
  simpanAtur(nama, isi) { this.sql.exec('INSERT INTO pengaturan VALUES (?,?) ON CONFLICT(nama) DO UPDATE SET isi = excluded.isi', nama, String(isi)); }
  /** Semua tersimpan atau tidak sama sekali; nomor versi naik supaya layar lain memuat ulang. */
  tulis(f) { return this.ctx.storage.transactionSync(() => { const h = f(); this.simpanAtur('versi', Number(this.atur('versi') ?? 0) + 1); return h; }); }

  async fetch(req) {
    const url = new URL(req.url), rute = Object.hasOwn(RUTE, `${req.method} ${url.pathname}`) && RUTE[`${req.method} ${url.pathname}`];
    if (!rute) return jawab({ salah: 'Alamat tidak ditemukan.' }, 404);
    try {
      const saya = await this.siapa(req);
      if (rute[0] && !saya) return jawab({ salah: 'Silakan masuk lagi.' }, 401);
      if (rute[0] === 'admin' && saya.peran !== 'admin') return jawab({ salah: 'Hanya admin yang bisa melakukan ini.' }, 403);
      let isi = null;
      if (req.method === 'POST') {
        isi = await req.text();
        if (rute[1] !== 'imporBagian') { try { isi = JSON.parse(isi); } catch { isi = null; } if (!isi || typeof isi !== 'object') throw new Salah('Isian tidak terbaca.'); }
      }
      const h = await this[rute[1]](isi, { url, saya, req });
      return h instanceof Response ? h : jawab(h ?? { ok: true });
    } catch (e) {
      if (e instanceof Salah) return jawab({ salah: e.message }, 400);
      console.error(e);
      return jawab({ salah: 'Terjadi kesalahan di server. Coba lagi.' }, 500);
    }
  }

  // ---------- Akun ----------
  async siapa(req) {
    const k = req.headers.get('Cookie')?.match(/(?:^|;\s*)__Host-sesi=([0-9a-f]{64})/)?.[1];
    if (!k) return null;
    const tanda = await sidik(k), kini = Date.now();
    const s = this.satu('SELECT p.id, p.nama, p.peran, s.habis FROM sesi s JOIN pengguna p ON p.id = s.pengguna WHERE s.tanda = ? AND s.habis > ?', tanda, kini);
    if (!s) return null;
    if (s.habis - kini < SESI - 3600e3) this.sql.exec('UPDATE sesi SET habis = ? WHERE tanda = ?', kini + SESI, tanda);
    return { id: s.id, nama: s.nama, peran: s.peran, tanda };
  }
  adaAdmin() { return !!this.satu("SELECT 1 AS x FROM pengguna WHERE peran = 'admin'"); }
  kode() { const k = this.env.KODE_AWAL; return typeof k === 'string' && k.length >= KODE_MIN ? k : null; }
  saya(_, { saya }) { return { saya: saya && { id: saya.id, nama: saya.nama, peran: saya.peran }, adaAdmin: this.adaAdmin(), adaKode: !!this.kode() }; }
  /** Percobaan dicatat dulu, sebelum ada jeda, agar tebakan serentak tetap terhitung. */
  coba(nama) {
    const kini = Date.now();
    this.sql.exec('DELETE FROM percobaan WHERE waktu < ?', kini - JENDELA);
    if (this.satu('SELECT COUNT(*) AS n FROM percobaan WHERE nama = ?', nama).n >= MAKS_GAGAL) throw new Salah('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
    this.sql.exec('INSERT INTO percobaan VALUES (?,?)', nama, kini);
  }
  lupakan(nama) { this.sql.exec('DELETE FROM percobaan WHERE nama = ?', nama); }
  /** Browser sudah memperlambat kata sandi (PBKDF2 600.000 putaran). Yang disimpan hanya sidik dari hasilnya. */
  bacaSandi(s) { if (!/^[0-9a-f]{64}$/.test(s ?? '')) throw new Salah('Kata sandi tidak terbaca.'); return s; }
  async masukkan(p) {
    const k = acak(), tanda = await sidik(k), kini = Date.now();
    this.sql.exec('DELETE FROM sesi WHERE habis < ?', kini);
    this.sql.exec('INSERT INTO sesi VALUES (?,?,?)', tanda, p.id, kini + SESI);
    return jawab({ ok: true }, 200, kue(k, 30 * 86400));
  }
  async login(d) {
    const nama = String(d.nama ?? '').trim().toLowerCase().slice(0, 30), sandi = this.bacaSandi(d.sandi);
    this.coba('u:' + nama);
    const p = this.satu('SELECT * FROM pengguna WHERE nama = ?', nama);
    const s = await sidik((p?.garam ?? 'kosong') + sandi);
    if (!p || !sama(s, p.sandi)) throw new Salah('Nama pengguna atau kata sandi salah.');
    this.lupakan('u:' + nama);
    return this.masukkan(p);
  }
  /** Admin pertama, atau pemulihan admin. Hanya dengan KODE_AWAL dari pengaturan Cloudflare. */
  async aturAdmin(d) {
    const nama = bacaNama(d.nama), sandi = this.bacaSandi(d.sandi), kode = this.kode();
    if (!kode) throw new Salah('KODE_AWAL belum diisi di pengaturan Cloudflare.');
    this.coba('kode');
    if (!sama(await sidik(String(d.kode ?? '').trim()), await sidik(kode.trim()))) throw new Salah('Kode awal salah.');
    this.lupakan('kode');
    const garam = acak(), s = await sidik(garam + sandi);
    this.ctx.storage.transactionSync(() => {
      this.sql.exec("INSERT INTO pengguna (nama,garam,sandi,peran) VALUES (?,?,?,'admin') ON CONFLICT(nama) DO UPDATE SET garam = excluded.garam, sandi = excluded.sandi, peran = 'admin'", nama, garam, s);
      this.sql.exec('DELETE FROM sesi WHERE pengguna = (SELECT id FROM pengguna WHERE nama = ?)', nama);
      this.lupakan('u:' + nama);
    });
    return this.masukkan(this.satu('SELECT id FROM pengguna WHERE nama = ?', nama));
  }
  logout(_, { saya }) { if (saya) this.sql.exec('DELETE FROM sesi WHERE tanda = ?', saya.tanda); return jawab({ ok: true }, 200, kue('', 0)); }
  pengguna() { return this.semua('SELECT id, nama, peran FROM pengguna ORDER BY peran, nama'); }
  async penggunaBaru(d) {
    const nama = bacaNama(d.nama), garam = acak(), s = await sidik(garam + this.bacaSandi(d.sandi));
    if (!Object.hasOwn(PERAN, d.peran)) throw new Salah('Pilih peran.');
    if (this.satu('SELECT 1 AS x FROM pengguna WHERE nama = ?', nama)) throw new Salah('Nama pengguna ini sudah dipakai.');
    this.sql.exec('INSERT INTO pengguna (nama,garam,sandi,peran) VALUES (?,?,?,?)', nama, garam, s, d.peran);
  }
  async penggunaSandi(d) {
    const garam = acak(), s = await sidik(garam + this.bacaSandi(d.sandi)), id = Number(d.id) || 0;
    if (!this.satu('SELECT 1 AS x FROM pengguna WHERE id = ?', id)) throw new Salah('Pengguna tidak ditemukan.');
    this.ctx.storage.transactionSync(() => {
      this.sql.exec('UPDATE pengguna SET garam = ?, sandi = ? WHERE id = ?', garam, s, id);
      this.sql.exec('DELETE FROM sesi WHERE pengguna = ?', id);
    });
  }
  penggunaHapus(d, { saya }) {
    const id = Number(d.id) || 0;
    if (id === saya.id) throw new Salah('Akun yang sedang dipakai tidak bisa dihapus.');
    this.ctx.storage.transactionSync(() => { this.sql.exec('DELETE FROM sesi WHERE pengguna = ?', id); this.sql.exec('DELETE FROM pengguna WHERE id = ?', id); });
  }

  // ---------- Membaca ----------
  data(_, { url }) {
    const versi = Number(this.atur('versi') ?? 0);
    if (url.searchParams.get('versi') === String(versi)) return { versi, sama: true };
    return { versi, impor: JSON.parse(this.atur('impor') ?? 'null'), barang: this.semua('SELECT * FROM barang'), ubahan: this.semua('SELECT * FROM ubahan'),
      bppb: this.semua('SELECT id,nomor,tanggal,unit,penerima,devisi,keperluan,storeman,oleh,batal FROM bppb WHERE NOT arsip'),
      transaksi: this.semua('SELECT id,jenis,tanggal,barang,nama,satuan,qty,no_dok,no_po,unit,penerima,devisi,storeman,keperluan,catatan,bppb_id,oleh,batal FROM transaksi') };
  }
  excel(_, { url }) {
    const id = url.searchParams.get('id') ?? '';
    if (JSON.parse(this.atur('impor') ?? 'null')?.id !== id) throw new Salah('Data baru saja diganti. Muat ulang halaman.');
    return jawab(this.semua('SELECT isi FROM berkas WHERE impor = ? AND n >= 0 ORDER BY n', id).map(r => r.isi).join(''));
  }

  // ---------- Mencatat ----------
  stok(kunci) {
    const id = JSON.parse(this.atur('impor') ?? 'null')?.id ?? '';
    if (this.peta?.id !== id) this.peta = { id, isi: new Map(JSON.parse(this.satu('SELECT isi FROM berkas WHERE impor = ? AND n = -1', id)?.isi ?? '[]').map(([k, nama, satuan, qty]) => [k, { nama, satuan, qty }])) };
    const b = this.peta.isi.get(kunci) ?? this.satu('SELECT nama, satuan, 0 AS qty FROM barang WHERE kunci = ?', kunci) ?? this.satu('SELECT nama, satuan, 0 AS qty FROM transaksi WHERE barang = ? AND NOT batal LIMIT 1', kunci);
    if (!b) throw new Salah('Pilih barang dari daftar yang muncul saat mengetik.');
    const app = this.satu("SELECT COALESCE(SUM(CASE jenis WHEN 'MASUK' THEN qty ELSE -qty END),0) AS n FROM transaksi WHERE barang = ? AND NOT batal", kunci).n;
    return { nama: b.nama, satuan: b.satuan, akhir: bulat(b.qty + app) };
  }
  kunciForm(d) { if (!UUID.test(d.kunci ?? '')) throw new Salah('Formulir kedaluwarsa. Muat ulang halaman.'); return d.kunci; }

  masuk(d, { saya }) {
    const kunci = this.kunciForm(d);
    if (this.satu('SELECT 1 AS x FROM transaksi WHERE kunci = ?', kunci)) return;  // klik ganda
    const barang = String(d.barang ?? ''), b = this.stok(barang);
    const isi = [bacaTanggal(d.tanggal), barang, b.nama, b.satuan, bacaQty(d.qty), teks(d, 'no_dok', 'Nomor GR'), teks(d, 'no_po', 'Nomor PO'), teks(d, 'storeman', 'Storeman', true), teks(d, 'catatan', 'Catatan'), kunci, sekarang(), saya.nama];
    this.tulis(() => this.sql.exec("INSERT INTO transaksi (jenis,tanggal,barang,nama,satuan,qty,no_dok,no_po,storeman,catatan,kunci,dibuat,oleh) VALUES ('MASUK',?,?,?,?,?,?,?,?,?,?,?,?)", ...isi));
  }
  masukBatal(d) {
    const t = this.satu("SELECT * FROM transaksi WHERE id = ? AND jenis = 'MASUK' AND NOT batal", Number(d.id) || 0);
    if (!t) throw new Salah('Hanya barang masuk yang dicatat di aplikasi yang bisa dibatalkan.');
    if (this.stok(t.barang).akhir < t.qty) throw new Salah('Tidak bisa dibatalkan karena barangnya sudah dipakai.');
    this.tulis(() => this.sql.exec('UPDATE transaksi SET batal = 1 WHERE id = ?', t.id));
  }
  bppb(d, { saya }) {
    const kunci = this.kunciForm(d), tanggal = bacaTanggal(d.tanggal), ada = this.satu('SELECT id FROM bppb WHERE kunci = ?', kunci);
    if (ada) return ada;
    const baris = (Array.isArray(d.baris) ? d.baris : []).filter(r => Array.isArray(r) && (r[0] || r[1])).map(([k, q]) => ({ k: String(k ?? ''), b: this.stok(String(k ?? '')), q: bacaQty(q) }));
    if (!baris.length) throw new Salah('Tambahkan minimal satu barang.');
    if (baris.length > 100) throw new Salah('Maksimal 100 barang per BPPB.');
    const minta = new Map();
    for (const { k, b, q } of baris) {
      minta.set(k, bulat((minta.get(k) ?? 0) + q));
      if (minta.get(k) > b.akhir) throw new Salah(`Stok ${b.nama} tidak cukup: tersedia ${String(b.akhir).replace('.', ',')} ${b.satuan}.`);
    }
    const unit = teks(d, 'unit', 'Kode unit').toUpperCase(), penerima = teks(d, 'penerima', 'Penerima', true).toUpperCase(), devisi = teks(d, 'devisi', 'Devisi').toUpperCase(), keperluan = teks(d, 'keperluan', 'Keperluan', true), storeman = teks(d, 'storeman', 'Storeman', true), dibuat = sekarang();
    return this.tulis(() => {
      const awalan = `BPPB/GDG/${tanggal.slice(0, 4)}${tanggal.slice(5, 7)}/`;
      const akhir = this.satu('SELECT MAX(CAST(SUBSTR(nomor, ?) AS INTEGER)) AS n FROM bppb WHERE nomor >= ? AND nomor < ?', awalan.length + 1, awalan, awalan + '~').n ?? 0;
      const nomor = awalan + String(akhir + 1).padStart(4, '0');
      const { id } = this.satu('INSERT INTO bppb (nomor,tanggal,unit,penerima,devisi,keperluan,storeman,kunci,dibuat,oleh) VALUES (?,?,?,?,?,?,?,?,?,?) RETURNING id', nomor, tanggal, unit, penerima, devisi, keperluan, storeman, kunci, dibuat, saya.nama);
      for (const { k, b, q } of baris) this.sql.exec("INSERT INTO transaksi (jenis,tanggal,barang,nama,satuan,qty,no_dok,unit,penerima,devisi,storeman,keperluan,bppb_id,dibuat,oleh) VALUES ('KELUAR',?,?,?,?,?,?,?,?,?,?,?,?,?,?)", tanggal, k, b.nama, b.satuan, q, nomor, unit, penerima, devisi, storeman, keperluan, id, dibuat, saya.nama);
      return { id };
    });
  }
  bppbBatal(d) {
    const id = Number(d.id) || 0;
    if (!this.satu('SELECT 1 AS x FROM bppb WHERE id = ? AND NOT batal AND NOT arsip', id)) throw new Salah('BPPB tidak ditemukan atau sudah dibatalkan.');
    this.tulis(() => { this.sql.exec('UPDATE bppb SET batal = 1 WHERE id = ?', id); this.sql.exec('UPDATE transaksi SET batal = 1 WHERE bppb_id = ?', id); });
  }
  simpanUbahan(kunci, d) {
    const isi = [teks(d, 'lokasi', 'Lokasi'), bacaBatas(d.min, 'Stok minimum'), bacaBatas(d.maks, 'Stok maksimum')];
    this.sql.exec('INSERT INTO ubahan VALUES (?,?,?,?) ON CONFLICT(kunci) DO UPDATE SET lokasi = excluded.lokasi, min = excluded.min, maks = excluded.maks', kunci, ...isi);
  }
  barangUbah(d) { const k = String(d.barang ?? ''); this.stok(k); this.tulis(() => this.simpanUbahan(k, d)); }
  barangBaru(d) {
    const nama = teks(d, 'nama', 'Nama', true), kunci = nama.toUpperCase();
    let ada = true;
    try { this.stok(kunci); } catch { ada = false; }
    if (ada) throw new Salah('Barang dengan nama ini sudah ada.');
    const isi = [teks(d, 'kode', 'Kode', false, 40), teks(d, 'brand', 'Brand', false, 80).toUpperCase(), teks(d, 'part_no', 'Part number', false, 80), teks(d, 'satuan', 'Satuan', true, 20).toUpperCase()];
    this.tulis(() => { this.sql.exec('INSERT INTO barang VALUES (?,?,?,?,?,?)', kunci, nama, ...isi); this.simpanUbahan(kunci, d); });
    return { kunci };
  }

  // ---------- Impor. Excel dibaca di browser admin; server menyimpan hasilnya. ----------
  imporBagian(isi, { url }) {
    const id = url.searchParams.get('id'), n = Number(url.searchParams.get('n'));
    if (!UUID.test(id ?? '') || !Number.isInteger(n) || n < 0 || n > 20 || !isi || isi.length > BAGIAN || !/^[A-Za-z0-9+/=]+$/.test(isi)) throw new Salah('Bagian berkas tidak terbaca.');
    if (JSON.parse(this.atur('impor') ?? 'null')?.id === id) throw new Salah('Impor ini sudah selesai.');
    this.sql.exec('INSERT OR REPLACE INTO berkas VALUES (?,?,?)', id, n, isi);
  }
  impor(d) {
    const { id, bagian, stok } = d;
    if (!UUID.test(id ?? '') || !Array.isArray(stok) || !stok.length || !stok.every(r => Array.isArray(r) && r.length === 4 && typeof r[0] === 'string' && typeof r[1] === 'string' && typeof r[2] === 'string' && Number.isFinite(r[3]))) throw new Salah('Data impor tidak terbaca.');
    if (!bagian || this.satu('SELECT COUNT(*) AS n FROM berkas WHERE impor = ? AND n >= 0', id).n !== bagian) throw new Salah('Unggahan tidak lengkap. Coba lagi.');
    const peta = JSON.stringify(stok);
    if (new TextEncoder().encode(peta).length > 1_900_000) throw new Salah('Daftar barang terlalu besar.');
    const berkas = teks(d, 'berkas', 'Nama berkas', true);
    this.tulis(() => {
      this.sql.exec('INSERT OR REPLACE INTO berkas VALUES (?,-1,?)', id, peta);
      this.sql.exec('DELETE FROM berkas WHERE impor <> ?', id);
      if (d.hapus === true) { this.sql.exec('DELETE FROM transaksi'); this.sql.exec('UPDATE bppb SET arsip = 1'); }  // nomor BPPB lama tidak dipakai ulang
      this.simpanAtur('impor', JSON.stringify({ id, berkas, waktu: sekarang() }));
    });
  }
}
