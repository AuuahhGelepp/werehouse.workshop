// Aturan gudang: membaca Excel, menghitung stok, memeriksa isian. Dipakai browser dan server.
import { bukaXlsx } from './xlsx.js';

export class Salah extends Error {}
export const STATUS = { aman: 'Aman', order: 'Perlu order', habis: 'Habis', minus: 'Minus' };
export const PERAN = { admin: 'Admin', pembaca: 'Pembaca' };
export const SANDI_MIN = 10;
const WIT = 9 * 3600e3;  // Papua, tanpa tergantung jam server atau zona waktu perangkat
export const sekarang = () => new Date(Date.now() + WIT).toISOString().slice(0, 19);
export const hariIni = () => sekarang().slice(0, 10);
export const bulat = n => { const h = Math.round(n * 1000) / 1000; return h === 0 ? 0 : h; };

// ---------- Impor Excel ----------
/** Isi sel menjadi teks bersih. Angka 0 dan #N/A di berkas ini berarti kosong. */
export function rapi(v) {
  if (v === null || v === undefined || v === 0 || v === false) return '';
  const s = (v === true ? 'True' : typeof v === 'object' ? v.tgl ?? String(v.jam) : String(v)).split(/\s+/).filter(Boolean).join(' ');
  return s === '0' || s === '-' || s.startsWith('#') ? '' : s;
}
export const kunciNama = v => rapi(v).toUpperCase();
const angka = v => typeof v === 'number' ? v : null;
const judulkan = s => s.toLowerCase().replace(/\p{L}+/gu, w => w[0].toUpperCase() + w.slice(1));

async function* tabel(buku, nama, wajib) {
  if (!buku.lembar.includes(nama)) throw new Salah(`Lembar "${nama}" tidak ada di berkas ini.`);
  let posisi = null;
  const siapkan = r => {
    const urut = {};
    posisi = new Map();
    for (let i = 0; i < r.length; i++) {
      const j = rapi(r[i]).toLowerCase();
      urut[j] = (urut[j] ?? 0) + 1;
      posisi.set(urut[j] === 1 ? j : `${j}#${urut[j]}`, i);
    }
    const kurang = wajib.filter(k => !posisi.has(k.toLowerCase()));
    if (kurang.length) throw new Salah(`Kolom ${kurang.join(', ')} tidak ada di lembar "${nama}".`);
  };
  for await (const [n, r] of buku.baris(nama)) {
    if (!posisi) siapkan(n === 1 ? r : []);
    else yield [n, k => r[posisi.get(k)] ?? null];
  }
  if (!posisi) siapkan([]);
}

export async function bacaExcel(buf) {
  let buku;
  try { buku = await bukaXlsx(buf); } catch { throw new Salah('Berkas tidak bisa dibaca. Pastikan formatnya .xlsx dan tidak berkata sandi.'); }
  const barang = new Map(), transaksi = [], temuan = [], kembar = new Set();
  for await (const [n, k] of tabel(buku, 'DB', ['Item Code', 'DESCRIPTION', 'Satuan', 'MIN'])) {
    const kunci = kunciNama(k('description'));
    if (!kunci) continue;
    if (barang.has(kunci)) {
      temuan.push(['nama_ganda', kunci, `Tertulis lagi di baris ${n} lembar DB, kode ${rapi(k('item code')) || 'kosong'}, brand ${rapi(k('brand/pemasok')) || 'kosong'}`]);
      continue;
    }
    barang.set(kunci, { kunci, nama: rapi(k('description')), kode: rapi(k('item code')) || rapi(k('material code yy')), brand: rapi(k('brand/pemasok')).toUpperCase(), part_no: rapi(k('part number')),
      satuan: rapi(k('satuan')).toUpperCase(), lokasi: rapi(k('location')), kelas: rapi(k('class 1')).toUpperCase(), kritis: +(rapi(k('critical')).toLowerCase() === 'critical'), min: angka(k('min')), maks: angka(k('max')) });
  }
  for await (const [n, k] of tabel(buku, 'TRANSAKSI', ['code', 'Tanggal', 'Nama Material', 'Qty', 'Transaksi'])) {
    const kunci = kunciNama(k('nama material'));
    if (!kunci) continue;
    const kode = rapi(k('code')).toUpperCase(), tgl = k('tanggal'), qty = angka(k('qty'));
    if (!['IN', 'OUT'].includes(kode) || !tgl?.tgl || qty === null || qty < 0) {
      temuan.push(['dilewati', null, `Baris ${n} TRANSAKSI dilewati: kode "${kode}", tanggal "${rapi(tgl)}", qty "${rapi(k('qty'))}"`]);
      continue;
    }
    if (!barang.has(kunci)) {
      temuan.push(['tak_ada_db', kunci, `Dipakai di baris ${n} TRANSAKSI, tetapi tidak ada di lembar DB`]);
      barang.set(kunci, { kunci, nama: rapi(k('nama material')), kode: rapi(k('material code')), brand: rapi(k('brand')).toUpperCase(), part_no: rapi(k('part number')), satuan: rapi(k('satuan')).toUpperCase(), lokasi: '', kelas: '', kritis: 0, min: null, maks: null });
    }
    const keluar = kode === 'OUT';
    const t = { jenis: keluar ? 'KELUAR' : 'MASUK', awal: +(!keluar && rapi(k('note')).toLowerCase() === 'stock opname untuk stock awal'), tanggal: tgl.tgl.slice(0, 10), barang: kunci, qty,
      no_dok: keluar ? rapi(k('no gi')) : rapi(k('no gr/gt/ti accurate')) || rapi(k('no gr/gt/ti yy')), no_po: rapi(k('no po')) || rapi(k('po yy')), unit: rapi(k('kode unit')).toUpperCase(),
      penerima: rapi(k('penerima')).toUpperCase(), devisi: rapi(k('devisi')).toUpperCase(), storeman: judulkan(rapi(k('storeman'))), keperluan: rapi(k('keterangan#2')) || rapi(k('peruntuk')), catatan: rapi(k('note')) || rapi(k('keterangan')) };
    // Hanya baris bernomor dokumen yang bisa disebut kembar; tanpa nomor, isi yang sama bisa wajar.
    if (t.no_dok && !t.awal) {
      const tanda = JSON.stringify(t);
      if (kembar.has(tanda)) temuan.push(['kembar', kunci, `Baris ${n}: ${kode} ${qty} pada ${t.tanggal}, dokumen ${t.no_dok}, sama persis dengan baris sebelumnya`]);
      kembar.add(tanda);
    }
    transaksi.push({ ...t, qty_excel: angka(k('transaksi')) ?? 0, baris: n });
  }
  if (!transaksi.length) throw new Salah('Tidak ada transaksi yang bisa dibaca di berkas ini.');
  for (const [kode, isi] of Map.groupBy(barang.values(), b => b.kode)) if (kode && isi.length > 1) for (const b of isi) temuan.push(['kode_ganda', b.kunci, `Kode ${kode} dipakai ${isi.length} barang`]);
  return { barang: [...barang.values()], transaksi, temuan };
}

/** Stok menurut Excel per barang, dipakai server untuk menolak pengeluaran yang melebihi stok. */
export function stokExcel({ barang, transaksi }) {
  const s = new Map(barang.map(b => [b.kunci, 0]));
  for (const t of transaksi) s.set(t.barang, s.get(t.barang) + (t.jenis === 'MASUK' ? t.qty : -t.qty));
  return barang.map(b => [b.kunci, b.nama, b.satuan, bulat(s.get(b.kunci))]);
}

// ---------- Kemasan data (gzip + base64) ----------
export async function kemas(o) {
  const b = new Uint8Array(await new Response(new Blob([JSON.stringify(o)]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer());
  let s = '';
  for (let i = 0; i < b.length; i += 32768) s += String.fromCharCode(...b.subarray(i, i + 32768));
  return btoa(s);
}
export const bongkar = s => new Response(new Blob([Uint8Array.from(atob(s), c => c.charCodeAt(0))]).stream().pipeThrough(new DecompressionStream('gzip'))).json();

// ---------- Menghitung stok ----------
/** excel: hasil bacaExcel. app: catatan yang dibuat di aplikasi. */
export function bangun(excel, app) {
  const barang = new Map();
  const baru = b => barang.set(b.kunci, { kode: '', brand: '', part_no: '', lokasi: '', kelas: '', kritis: 0, min: null, maks: null, ...b, awal: 0, masuk: 0, keluar: 0, stok_excel: null, hitung_excel: 0, terakhir: null, transaksi: [] });
  for (const b of excel.barang) baru(b);
  for (const b of app.barang) if (!barang.has(b.kunci)) baru(b);
  for (const u of app.ubahan) if (barang.has(u.kunci)) Object.assign(barang.get(u.kunci), { lokasi: u.lokasi, min: u.min, maks: u.maks });
  const semua = [...excel.transaksi.map((t, i) => ({ ...t, urut: i })), ...app.transaksi.map(t => ({ ...t, app: true, urut: 1e9 + t.id }))];
  const hidup = semua.filter(t => !t.batal);
  for (const t of hidup) {
    if (!barang.has(t.barang)) baru({ kunci: t.barang, nama: t.nama, satuan: t.satuan });  // sudah hilang dari Excel, tetapi ada catatannya di aplikasi
    const b = barang.get(t.barang);
    b[t.awal ? 'awal' : t.jenis === 'MASUK' ? 'masuk' : 'keluar'] += t.qty;
    if (!t.app) { b.stok_excel = (b.stok_excel ?? 0) + t.qty_excel; b.hitung_excel += t.jenis === 'MASUK' ? t.qty : -t.qty; }
    if (!b.terakhir || t.tanggal > b.terakhir) b.terakhir = t.tanggal;
    b.transaksi.push(t);
    t.b = b;
  }
  for (const b of barang.values()) {
    b.akhir = bulat(b.awal + b.masuk - b.keluar);
    b.status = b.akhir < 0 ? 'minus' : b.min !== null && b.akhir < b.min ? 'order' : b.akhir === 0 ? 'habis' : 'aman';
    if (b.stok_excel !== null) { b.stok_excel = bulat(b.stok_excel); b.hitung_excel = bulat(b.hitung_excel); }
  }
  hidup.sort((a, b) => a.tanggal < b.tanggal ? 1 : a.tanggal > b.tanggal ? -1 : b.urut - a.urut);
  const nama = [...barang.values()].sort((a, b) => a.nama < b.nama ? -1 : a.nama > b.nama ? 1 : 0);
  return { barang, urutNama: nama, transaksi: hidup, bppb: app.bppb, temuan: excel.temuan };
}

/** Kartu stok satu barang, terbaru di atas. */
export function kartu(b) {
  let saldo = 0;
  const jenis = t => t.awal ? 0 : t.jenis === 'MASUK' ? 1 : 2;
  return [...b.transaksi].sort((x, y) => x.tanggal < y.tanggal ? -1 : x.tanggal > y.tanggal ? 1 : jenis(x) - jenis(y) || x.urut - y.urut)
    .map(t => ({ ...t, saldo: saldo = bulat(saldo + (t.jenis === 'MASUK' ? t.qty : -t.qty)) })).reverse();
}

/** Setiap kata harus ada di salah satu kolom. */
export function cocok(q) {
  const kata = (q ?? '').toLowerCase().split(/\s+/).filter(Boolean);
  return (...kolom) => { if (!kata.length) return true; const k = kolom.map(v => (v ?? '').toLowerCase()); return kata.every(w => k.some(v => v.includes(w))); };
}

// ---------- Memeriksa isian ----------
export function bacaQty(s, label = 'Jumlah') {
  const t = String(s ?? '').trim(), n = Number(t.replace(',', '.'));
  if (!/^\d{1,9}([.,]\d{1,3})?$/.test(t) || !n) throw new Salah(`${label} harus angka lebih dari 0, misalnya 12 atau 2,5 (tanpa titik ribuan).`);
  return n;
}
export function bacaBatas(s, label) {
  const t = String(s ?? '').trim();
  if (!t) return null;
  if (t === '0') return 0;
  try { return bacaQty(t); } catch { throw new Salah(`${label} harus angka, atau dikosongkan.`); }
}
export function bacaTanggal(s) {
  if (!/^\d{4}-\d\d-\d\d$/.test(s ?? '') || Number.isNaN(Date.parse(s)) || new Date(s).toISOString().slice(0, 10) !== s) throw new Salah('Tanggal belum benar.');
  if (s > hariIni()) throw new Salah('Tanggal tidak boleh lebih dari hari ini.');
  return s;
}
export function teks(d, k, label, wajib = false, maks = 200) {
  const v = (typeof d[k] === 'string' ? d[k] : '').split(/\s+/).filter(Boolean).join(' ');
  if (wajib && !v) throw new Salah(`${label} wajib diisi.`);
  if (v.length > maks) throw new Salah(`${label} maksimal ${maks} karakter.`);
  return v;
}
export function bacaNama(s) {
  const n = String(s ?? '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(n)) throw new Salah('Nama pengguna harus 3-30 karakter: huruf, angka, titik, garis bawah, atau strip.');
  return n;
}
