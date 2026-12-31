// Pengujian server. Jalankan server lokal dengan data kosong dulu (lihat PASANG-CLOUDFLARE.md), lalu: node --test cloudflare/tests/uji.mjs
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { bacaExcel, bangun, bongkar, hariIni, kartu, kemas, stokExcel } from '../public/inti.js';
import { buatXlsx, bukaXlsx } from '../public/xlsx.js';

const ALAMAT = process.env.ALAMAT ?? 'http://localhost:8787', KODE = process.env.KODE_AWAL ?? 'kode-uji-lokal-123';
const sandi = c => c.repeat(64), uuid = () => crypto.randomUUID();
class Orang {
  async kirim(jalur, isi, kepala = {}) {
    const r = await fetch(ALAMAT + '/api/' + jalur, { method: isi === undefined ? 'GET' : 'POST', headers: { Origin: ALAMAT, ...(this.kue && { Cookie: this.kue }), ...kepala }, body: isi === undefined ? undefined : typeof isi === 'string' ? isi : JSON.stringify(isi) });
    const k = r.headers.get('Set-Cookie');
    if (k) { this.kepalaKue = k; this.kue = k.split(';')[0]; }
    const t = await r.text();
    let j = t; try { j = JSON.parse(t); } catch { /* teks biasa */ }
    return { status: r.status, j, r };
  }
  async ok(...a) { const x = await this.kirim(...a); assert.equal(x.status, 200, JSON.stringify(x.j)); return x.j; }
  async gagal(pola, ...a) { const x = await this.kirim(...a); assert.equal(x.status, 400, JSON.stringify(x.j)); assert.match(x.j.salah, pola); }
}
const contoh = (qty = 10) => ({ temuan: [], barang: [{ kunci: 'BAUT M8', nama: 'Baut M8', kode: '101', brand: '', part_no: '', satuan: 'PCS', lokasi: 'RAK 1', kelas: '', kritis: 0, min: 20, maks: null }],
  transaksi: [{ jenis: 'MASUK', awal: 1, tanggal: '2026-07-24', barang: 'BAUT M8', qty, qty_excel: qty, no_dok: '', no_po: '', unit: '', penerima: '', devisi: '', storeman: '', keperluan: '', catatan: '', baris: 2 }] });
async function impor(o, x, hapus = false) {
  const id = uuid();
  await o.ok(`impor/bagian?id=${id}&n=0`, await kemas(x));
  await o.ok('impor', { id, bagian: 1, berkas: 'a.xlsx', stok: stokExcel(x), hapus });
}
async function model(o) { const d = await o.ok('data'); return { d, m: bangun(await bongkar(await o.ok('excel?id=' + d.impor.id)), d) }; }
const akhir = async o => (await model(o)).m.barang.get('BAUT M8').akhir;
const form = k => ({ kunci: uuid(), tanggal: hariIni(), storeman: 'Jian', penerima: 'Yusuf', keperluan: 'uji', ...k });
const a = new Orang(), p = new Orang(), asing = new Orang();
const BACA = ['data', 'excel?id=x', 'pengguna'], TULIS = ['bppb', 'bppb/batal', 'masuk', 'masuk/batal', 'barang', 'barang/ubah', 'impor/bagian', 'impor', 'pengguna', 'pengguna/sandi', 'pengguna/hapus'];

test('tanpa login semua tertutup', async () => {
  for (const u of BACA) assert.equal((await asing.kirim(u)).status, 401, u);
  for (const u of TULIS) assert.equal((await asing.kirim(u, {})).status, 401, u);
  assert.equal((await asing.kirim('constructor')).status, 404);
});
test('admin pertama perlu kode awal', async () => {
  assert.deepEqual(await asing.ok('saya'), { saya: null, adaAdmin: false, adaKode: true });
  await asing.gagal(/Kode awal salah/, 'admin', { nama: 'penyusup', sandi: sandi('a'), kode: 'tebakan-saja-1' });
  await a.ok('admin', { nama: 'Bos', sandi: sandi('a'), kode: KODE });
  for (const x of ['__Host-', 'HttpOnly', 'Secure', 'SameSite=Lax']) assert.ok(a.kepalaKue.includes(x));
  assert.equal((await a.ok('saya')).saya.nama, 'bos');
});
test('permintaan dari situs lain ditolak', async () => {
  assert.equal((await a.kirim('logout', {}, { Origin: 'https://jahat.example' })).status, 403);
  assert.equal((await a.ok('saya')).saya.nama, 'bos');
});
test('impor, lalu pembaca hanya bisa melihat', async () => {
  assert.equal((await a.ok('data')).impor, null);
  await impor(a, contoh());
  await a.ok('pengguna', { nama: 'budi', sandi: sandi('b'), peran: 'pembaca' });
  await a.gagal(/sudah dipakai/, 'pengguna', { nama: 'BUDI', sandi: sandi('b'), peran: 'admin' });
  await a.gagal(/Pilih peran/, 'pengguna', { nama: 'lain', sandi: sandi('b'), peran: 'constructor' });
  await p.ok('login', { nama: ' Budi ', sandi: sandi('b') });
  assert.equal(await akhir(p), 10);
  assert.equal((await p.kirim('pengguna')).status, 403);
  for (const u of TULIS) assert.equal((await p.kirim(u, {})).status, 403, u);
});
test('BPPB: stok, klik ganda, dan pembatalan', async () => {
  const f = form({ baris: [['BAUT M8', '2,5'], ['', '']] }), { id } = await a.ok('bppb', f);
  assert.equal((await a.ok('bppb', f)).id, id);
  assert.equal(await akhir(a), 7.5);
  for (const [pola, b] of [[/tidak cukup/, [['BAUT M8', '5'], ['BAUT M8', '5']]], [/lebih dari 0/, [['BAUT M8', '0']]], [/lebih dari 0/, [['BAUT M8', '1.000,5']]], [/Pilih barang/, [['', '3']]], [/Pilih barang/, [['TIDAK ADA', '3']]], [/minimal satu/, []]]) await a.gagal(pola, 'bppb', form({ baris: b }));
  await a.gagal(/lebih dari hari ini/, 'bppb', form({ tanggal: '2999-01-01', baris: [['BAUT M8', '1']] }));
  await a.gagal(/Tanggal belum benar/, 'bppb', form({ tanggal: '2026-02-31', baris: [['BAUT M8', '1']] }));
  await a.gagal(/Penerima wajib/, 'bppb', form({ penerima: ' ', baris: [['BAUT M8', '1']] }));
  await a.ok('bppb/batal', { id });
  await a.gagal(/sudah dibatalkan/, 'bppb/batal', { id });
  assert.equal(await akhir(a), 10);
});
test('pengambilan bersamaan tidak melebihi stok', async () => {
  const r = await Promise.all(Array.from({ length: 8 }, () => a.kirim('bppb', form({ baris: [['BAUT M8', '4']] }))));
  assert.equal(r.filter(x => x.status === 200).length, 2);
  const { d } = await model(a);
  assert.deepEqual(d.bppb.map(b => b.nomor.slice(-4)), ['0001', '0002', '0003']);
  assert.equal(await akhir(a), 2);
});
test('barang masuk dan barang baru', async () => {
  const f = form({ barang: 'BAUT M8', qty: '5' });
  await a.ok('masuk', f); await a.ok('masuk', f);
  assert.equal(await akhir(a), 7);
  const t = (await model(a)).d.transaksi.find(x => x.jenis === 'MASUK');
  await a.ok('bppb', form({ baris: [['BAUT M8', '4']] }));
  await a.gagal(/sudah dipakai/, 'masuk/batal', { id: t.id });
  await a.ok('barang', { nama: 'Oli  Baru', satuan: 'ltr', min: '2,5' });
  await a.gagal(/sudah ada/, 'barang', { nama: 'oli baru', satuan: 'ltr' });
  await a.gagal(/sudah ada/, 'barang', { nama: 'baut m8', satuan: 'pcs' });
  await a.ok('masuk', form({ barang: 'OLI BARU', qty: '1' }));
  const b = (await model(a)).m.barang.get('OLI BARU');
  assert.deepEqual([b.nama, b.satuan, b.akhir, b.min, b.status], ['Oli Baru', 'LTR', 1, 2.5, 'order']);
});
test('impor ulang mempertahankan catatan aplikasi, atau menghapusnya', async () => {
  await a.ok('barang/ubah', { barang: 'BAUT M8', lokasi: 'RAK 9', min: '1', maks: '' });
  await impor(a, contoh(50));
  let b = (await model(a)).m.barang.get('BAUT M8');
  assert.deepEqual([b.akhir, b.lokasi, b.min, kartu(b)[0].saldo], [43, 'RAK 9', 1, 43]);
  await impor(a, contoh(50), true);
  assert.equal(await akhir(a), 50);
  const { id } = await a.ok('bppb', form({ baris: [['BAUT M8', '1']] })), { d } = await model(a);
  assert.equal(d.bppb.length, 1);
  assert.equal(d.bppb.find(x => x.id === id).nomor.slice(-4), '0005');  // nomor lama tidak dipakai ulang
  assert.equal((await a.ok('data?versi=' + d.versi)).sama, true);
  await a.gagal(/tidak lengkap/, 'impor', { id: uuid(), bagian: 1, berkas: 'x', stok: [['A', 'A', 'PCS', 1]] });
  assert.equal(await akhir(a), 49);
});
test('ganti sandi dan hapus mengeluarkan sesi', async () => {
  const daftar = await a.ok('pengguna'), id = n => daftar.find(x => x.nama === n).id;
  await a.ok('pengguna/sandi', { id: id('budi'), sandi: sandi('c') });
  assert.equal((await p.kirim('data')).status, 401);
  await p.gagal(/salah/, 'login', { nama: 'budi', sandi: sandi('b') });
  await p.ok('login', { nama: 'budi', sandi: sandi('c') });
  await a.gagal(/sedang dipakai/, 'pengguna/hapus', { id: id('bos') });
  await a.ok('pengguna/hapus', { id: id('budi') });
  assert.equal((await p.kirim('data')).status, 401);
});
test('tebakan kata sandi dibatasi, dan kode awal memulihkan admin', async () => {
  const r = await Promise.all(Array.from({ length: 12 }, () => asing.kirim('login', { nama: 'bos', sandi: sandi('0') })));
  assert.equal(r.filter(x => /Terlalu banyak/.test(x.j.salah)).length, 2);
  await asing.gagal(/Terlalu banyak/, 'login', { nama: 'bos', sandi: sandi('a') });
  await a.ok('logout', {});
  assert.equal((await a.kirim('data')).status, 401);
  await a.ok('admin', { nama: 'bos', sandi: sandi('d'), kode: KODE });
  await new Orang().ok('login', { nama: 'bos', sandi: sandi('d') });
});
test('unduhan Excel bisa dibaca, dan berkas rusak ditolak dengan pesan', async () => {
  const b = await bukaXlsx(await buatXlsx('Uji', ['A', 'B'], [['=1+1 <&>"', 2.5], ['', null]]).arrayBuffer()), baris = [];
  for await (const [, r] of b.baris('Uji')) baris.push(r);
  assert.deepEqual(baris, [['A', 'B'], ['=1+1 <&>"', 2.5], [null, null]]);
  await assert.rejects(bacaExcel(new TextEncoder().encode('bukan excel').buffer), /tidak bisa dibaca/);
  await assert.rejects(bacaExcel(await buatXlsx('DB', ['A'], []).arrayBuffer()), /Kolom .* tidak ada/);
});
