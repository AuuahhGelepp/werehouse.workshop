"""Penyimpanan dan aturan gudang. Tidak bergantung pada Flask."""
import datetime as dt
import re
import sqlite3
import uuid
from collections import Counter, defaultdict
from contextlib import contextmanager
from pathlib import Path

import openpyxl

SKEMA = """
CREATE TABLE IF NOT EXISTS barang (
  id INTEGER PRIMARY KEY, kunci TEXT NOT NULL UNIQUE, nama TEXT NOT NULL, kode TEXT NOT NULL DEFAULT '',
  brand TEXT NOT NULL DEFAULT '', part_no TEXT NOT NULL DEFAULT '', satuan TEXT NOT NULL DEFAULT '',
  lokasi TEXT NOT NULL DEFAULT '', kelas TEXT NOT NULL DEFAULT '', kritis INTEGER NOT NULL DEFAULT 0,
  min REAL, maks REAL, diubah INTEGER NOT NULL DEFAULT 0, sumber TEXT NOT NULL DEFAULT 'excel');
CREATE TABLE IF NOT EXISTS bppb (
  id INTEGER PRIMARY KEY, nomor TEXT NOT NULL UNIQUE, tanggal TEXT NOT NULL, unit TEXT NOT NULL, penerima TEXT NOT NULL,
  devisi TEXT NOT NULL, keperluan TEXT NOT NULL, storeman TEXT NOT NULL, kunci TEXT NOT NULL UNIQUE,
  dibuat TEXT NOT NULL, batal INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS transaksi (
  id INTEGER PRIMARY KEY, jenis TEXT NOT NULL CHECK (jenis IN ('MASUK','KELUAR')), awal INTEGER NOT NULL DEFAULT 0,
  tanggal TEXT NOT NULL, barang_id INTEGER NOT NULL REFERENCES barang(id), qty REAL NOT NULL CHECK (qty >= 0),
  qty_excel REAL, no_dok TEXT NOT NULL DEFAULT '', no_po TEXT NOT NULL DEFAULT '', unit TEXT NOT NULL DEFAULT '',
  penerima TEXT NOT NULL DEFAULT '', devisi TEXT NOT NULL DEFAULT '', storeman TEXT NOT NULL DEFAULT '',
  keperluan TEXT NOT NULL DEFAULT '', catatan TEXT NOT NULL DEFAULT '', sumber TEXT NOT NULL, baris INTEGER,
  bppb_id INTEGER REFERENCES bppb(id), kunci TEXT UNIQUE, batal INTEGER NOT NULL DEFAULT 0);
CREATE INDEX IF NOT EXISTS ix_t_barang ON transaksi(barang_id);
CREATE INDEX IF NOT EXISTS ix_t_tanggal ON transaksi(tanggal);
CREATE TABLE IF NOT EXISTS temuan (jenis TEXT NOT NULL, barang_id INTEGER, uraian TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS impor (waktu TEXT NOT NULL, berkas TEXT NOT NULL, transaksi INTEGER NOT NULL, barang INTEGER NOT NULL);
DROP VIEW IF EXISTS stok;
CREATE VIEW stok AS
SELECT x.*, CASE WHEN akhir < 0 THEN 'minus' WHEN min IS NOT NULL AND akhir < min THEN 'order' WHEN akhir = 0 THEN 'habis' ELSE 'aman' END AS status
FROM (SELECT b.*, COALESCE(t.awal,0) AS awal, COALESCE(t.masuk,0) AS masuk, COALESCE(t.keluar,0) AS keluar,
        ROUND(COALESCE(t.awal,0)+COALESCE(t.masuk,0)-COALESCE(t.keluar,0),3) AS akhir, t.terakhir, t.stok_excel
      FROM barang b LEFT JOIN (
        SELECT barang_id, SUM(CASE WHEN awal THEN qty ELSE 0 END) AS awal,
          SUM(CASE WHEN jenis='MASUK' AND NOT awal THEN qty ELSE 0 END) AS masuk,
          SUM(CASE WHEN jenis='KELUAR' THEN qty ELSE 0 END) AS keluar, MAX(tanggal) AS terakhir,
          SUM(CASE WHEN sumber='excel' THEN qty_excel END) AS stok_excel
        FROM transaksi WHERE NOT batal GROUP BY barang_id) t ON t.barang_id = b.id) x;
"""
STATUS = {'aman': 'Aman', 'order': 'Perlu order', 'habis': 'Habis', 'minus': 'Minus'}


class Salah(Exception):
    """Kesalahan yang bisa diperbaiki pengguna; pesannya ditampilkan apa adanya."""


@contextmanager
def buka(path):
    con = sqlite3.connect(path, timeout=15, isolation_level=None)
    con.row_factory = sqlite3.Row
    con.execute('PRAGMA foreign_keys = ON')
    try:
        yield con
    finally:
        con.close()


@contextmanager
def tulis(con):
    """Transaksi tulis: semua tersimpan, atau tidak sama sekali."""
    con.execute('BEGIN IMMEDIATE')
    try:
        yield
        con.execute('COMMIT')
    except BaseException:
        con.execute('ROLLBACK')
        raise


def siapkan(path):
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    with buka(path) as con:
        con.executescript(f'BEGIN IMMEDIATE;{SKEMA}COMMIT;')  # utuh, walau beberapa proses mulai bersamaan


# ---------- Impor Excel ----------

def rapi(v):
    """Isi sel menjadi teks bersih. Angka 0 dan #N/A di berkas ini berarti kosong."""
    if v is None or v == 0:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = ' '.join(str(v).split())
    return '' if s in ('0', '-') or s.startswith('#') else s


def kunci_nama(v):
    return rapi(v).upper()


def angka(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _tabel(buku, nama, wajib):
    """Membaca lembar berdasarkan judul kolom, jadi urutan kolom boleh berubah."""
    if nama not in buku.sheetnames:
        raise Salah(f'Lembar "{nama}" tidak ada di berkas ini.')
    baris = buku[nama].iter_rows(values_only=True)
    posisi, urut = {}, Counter()
    for i, j in enumerate(next(baris, ())):
        j = rapi(j).lower()
        urut[j] += 1
        posisi[j if urut[j] == 1 else f'{j}#{urut[j]}'] = i
    kurang = [k for k in wajib if k.lower() not in posisi]
    if kurang:
        raise Salah(f'Kolom {", ".join(kurang)} tidak ada di lembar "{nama}".')
    for n, r in enumerate(baris, 2):
        yield n, (lambda k, r=r: r[posisi[k]] if k in posisi and posisi[k] < len(r) else None)


def baca_excel(berkas):
    try:
        buku = openpyxl.load_workbook(berkas, read_only=True, data_only=True)
    except Exception as e:
        raise Salah('Berkas tidak bisa dibaca. Pastikan formatnya .xlsx dan tidak berkata sandi.') from e
    try:
        barang, temuan = {}, []
        for n, k in _tabel(buku, 'DB', ['Item Code', 'DESCRIPTION', 'Satuan', 'MIN']):
            kunci = kunci_nama(k('description'))
            if not kunci:
                continue
            if kunci in barang:
                temuan.append(('nama_ganda', kunci, f'Tertulis lagi di baris {n} lembar DB, kode {rapi(k("item code")) or "kosong"}, '
                               f'brand {rapi(k("brand/pemasok")) or "kosong"}'))
                continue
            barang[kunci] = dict(kunci=kunci, nama=rapi(k('description')), kode=rapi(k('item code')) or rapi(k('material code yy')), brand=rapi(k('brand/pemasok')).upper(),
                                 part_no=rapi(k('part number')), satuan=rapi(k('satuan')).upper(), lokasi=rapi(k('location')),
                                 kelas=rapi(k('class 1')).upper(), kritis=int(rapi(k('critical')).lower() == 'critical'),
                                 min=angka(k('min')), maks=angka(k('max')))
        transaksi, kembar = [], Counter()
        for n, k in _tabel(buku, 'TRANSAKSI', ['code', 'Tanggal', 'Nama Material', 'Qty', 'Transaksi']):
            kunci = kunci_nama(k('nama material'))
            if not kunci:
                continue
            kode, tgl, qty = rapi(k('code')).upper(), k('tanggal'), angka(k('qty'))
            if kode not in ('IN', 'OUT') or not isinstance(tgl, dt.datetime) or qty is None or qty < 0:
                temuan.append(('dilewati', None, f'Baris {n} TRANSAKSI dilewati: kode "{kode}", tanggal "{tgl}", qty "{k("qty")}"'))
                continue
            if kunci not in barang:
                temuan.append(('tak_ada_db', kunci, f'Dipakai di baris {n} TRANSAKSI, tetapi tidak ada di lembar DB'))
                barang[kunci] = dict(kunci=kunci, nama=rapi(k('nama material')), kode=rapi(k('material code')), brand=rapi(k('brand')).upper(),
                                     part_no=rapi(k('part number')), satuan=rapi(k('satuan')).upper(), lokasi='', kelas='', kritis=0, min=None, maks=None)
            keluar = kode == 'OUT'
            t = dict(jenis='KELUAR' if keluar else 'MASUK', awal=int(not keluar and rapi(k('note')).lower() == 'stock opname untuk stock awal'),
                     tanggal=tgl.date().isoformat(), kunci=kunci, qty=qty, qty_excel=angka(k('transaksi')) or 0,
                     no_dok=rapi(k('no gi')) if keluar else rapi(k('no gr/gt/ti accurate')) or rapi(k('no gr/gt/ti yy')),
                     no_po=rapi(k('no po')) or rapi(k('po yy')), unit=rapi(k('kode unit')).upper(), penerima=rapi(k('penerima')).upper(),
                     devisi=rapi(k('devisi')).upper(), storeman=rapi(k('storeman')).title(),
                     keperluan=rapi(k('keterangan#2')) or rapi(k('peruntuk')), catatan=rapi(k('note')) or rapi(k('keterangan')), baris=n)
            transaksi.append(t)
            # Hanya baris bernomor dokumen yang bisa disebut kembar; tanpa nomor, isi yang sama bisa wajar.
            if t['no_dok'] and not t['awal']:
                tanda = tuple(v for kk, v in t.items() if kk not in ('baris', 'qty_excel'))
                kembar[tanda] += 1
                if kembar[tanda] > 1:
                    temuan.append(('kembar', kunci, f'Baris {n}: {kode} {qty:g} pada {t["tanggal"]}, dokumen {t["no_dok"]}, sama persis dengan baris sebelumnya'))
    finally:
        buku.close()
    if not transaksi:
        raise Salah('Tidak ada transaksi yang bisa dibaca di berkas ini.')
    pemakai = defaultdict(list)
    for b in barang.values():
        if b['kode']:
            pemakai[b['kode']].append(b)
    for kode, isi in pemakai.items():
        if len(isi) > 1:
            temuan += [('kode_ganda', b['kunci'], f'Kode {kode} dipakai {len(isi)} barang') for b in isi]
    return barang, transaksi, temuan


def impor(path, berkas, nama_berkas, hapus_app=False):
    """Mengganti data dari Excel. Catatan yang dibuat di aplikasi dipertahankan kecuali hapus_app."""
    barang, transaksi, temuan = baca_excel(berkas)
    siapkan(path)
    cadangkan(path)
    with buka(path) as con, tulis(con):
        con.execute("DELETE FROM transaksi WHERE sumber = 'excel'")
        if hapus_app:
            con.execute('DELETE FROM transaksi')
            con.execute('DELETE FROM bppb')
        con.execute('DELETE FROM temuan')
        con.executemany("""INSERT INTO barang (kunci,nama,kode,brand,part_no,satuan,lokasi,kelas,kritis,min,maks)
            VALUES (:kunci,:nama,:kode,:brand,:part_no,:satuan,:lokasi,:kelas,:kritis,:min,:maks)
            ON CONFLICT(kunci) DO UPDATE SET nama=excluded.nama, kode=excluded.kode, brand=excluded.brand, part_no=excluded.part_no,
              satuan=excluded.satuan, kelas=excluded.kelas, kritis=excluded.kritis, sumber='excel',
              lokasi=CASE WHEN diubah THEN lokasi ELSE excluded.lokasi END,
              min=CASE WHEN diubah THEN min ELSE excluded.min END, maks=CASE WHEN diubah THEN maks ELSE excluded.maks END""", barang.values())
        ids = {r['kunci']: r['id'] for r in con.execute('SELECT id, kunci FROM barang')}
        hilang = [(i,) for k, i in ids.items() if k not in barang]
        con.executemany("DELETE FROM barang WHERE id = ? AND sumber = 'excel' AND NOT EXISTS (SELECT 1 FROM transaksi WHERE barang_id = barang.id)", hilang)
        con.executemany("""INSERT INTO transaksi (jenis,awal,tanggal,barang_id,qty,qty_excel,no_dok,no_po,unit,penerima,devisi,storeman,keperluan,catatan,sumber,baris)
            VALUES (:jenis,:awal,:tanggal,:barang_id,:qty,:qty_excel,:no_dok,:no_po,:unit,:penerima,:devisi,:storeman,:keperluan,:catatan,'excel',:baris)""",
                        [{**t, 'barang_id': ids[t['kunci']]} for t in transaksi])
        con.executemany('INSERT INTO temuan VALUES (?,?,?)', [(j, ids.get(k), u) for j, k, u in temuan])
        con.execute('INSERT INTO impor VALUES (?,?,?,?)', (sekarang(), nama_berkas, len(transaksi), len(barang)))
    return len(transaksi), len(barang)


def cadangkan(path):
    """Menyalin database sebelum impor; lima salinan terbaru disimpan."""
    path = Path(path)
    folder = path.parent / 'cadangan'
    folder.mkdir(exist_ok=True)
    with buka(path) as con:
        if not con.execute('SELECT 1 FROM impor').fetchone():
            return
        tujuan = sqlite3.connect(folder / f'gudang-{dt.datetime.now():%Y%m%d-%H%M%S}.db')
        con.backup(tujuan)
        tujuan.close()
    for lama in sorted(folder.glob('gudang-*.db'))[:-5]:
        lama.unlink()


# ---------- Pencatatan ----------

def sekarang():
    return dt.datetime.now().isoformat(timespec='seconds')


def baca_qty(s):
    t = str(s).strip()
    if not re.fullmatch(r'\d{1,9}([.,]\d{1,3})?', t) or float(t.replace(',', '.')) == 0:
        raise Salah('Jumlah harus angka lebih dari 0, misalnya 12 atau 2,5 (tanpa titik ribuan).')
    return float(t.replace(',', '.'))


def baca_tanggal(s):
    try:
        t = dt.date.fromisoformat(s)
    except (TypeError, ValueError):
        raise Salah('Tanggal belum benar.') from None
    if t > dt.date.today():
        raise Salah('Tanggal tidak boleh lebih dari hari ini.')
    return t.isoformat()


def teks(d, k, label, maks=200, wajib=False):
    v = ' '.join((d.get(k) or '').split())
    if wajib and not v:
        raise Salah(f'{label} wajib diisi.')
    if len(v) > maks:
        raise Salah(f'{label} maksimal {maks} karakter.')
    return v


def baca_kunci(d):
    try:
        return str(uuid.UUID(d.get('kunci') or ''))
    except ValueError:
        raise Salah('Formulir kedaluwarsa. Muat ulang halaman.') from None


def _barang(con, i):
    b = con.execute('SELECT * FROM stok WHERE id = ?', (i if str(i).isdigit() else -1,)).fetchone()
    if not b:
        raise Salah('Pilih barang dari daftar yang muncul saat mengetik.')
    return b


def catat_masuk(con, d):
    kunci = baca_kunci(d)
    with tulis(con):
        if con.execute('SELECT 1 FROM transaksi WHERE kunci = ?', (kunci,)).fetchone():
            return  # klik ganda
        b = _barang(con, d.get('barang_id'))
        con.execute("""INSERT INTO transaksi (jenis,tanggal,barang_id,qty,no_dok,no_po,storeman,catatan,sumber,kunci)
            VALUES ('MASUK',?,?,?,?,?,?,?,'app',?)""",
                    (baca_tanggal(d.get('tanggal')), b['id'], baca_qty(d.get('qty')), teks(d, 'no_dok', 'Nomor GR'), teks(d, 'no_po', 'Nomor PO'),
                     teks(d, 'storeman', 'Storeman', wajib=True), teks(d, 'catatan', 'Catatan'), kunci))


def buat_bppb(con, d, baris):
    """baris: daftar (barang_id, qty). Semua barang keluar bersama, atau tidak sama sekali."""
    kunci, tgl = baca_kunci(d), baca_tanggal(d.get('tanggal'))
    with tulis(con):
        ada = con.execute('SELECT id FROM bppb WHERE kunci = ?', (kunci,)).fetchone()
        if ada:
            return ada['id']
        isi = [(_barang(con, i), baca_qty(q)) for i, q in baris if i or q]
        if not isi:
            raise Salah('Tambahkan minimal satu barang.')
        minta = Counter()
        for b, q in isi:
            minta[b['id']] += q
            if minta[b['id']] > b['akhir']:
                raise Salah(f'Stok {b["nama"]} tidak cukup: tersedia {b["akhir"]:g} {b["satuan"]}.')
        awalan = f'BPPB/GDG/{tgl[:4]}{tgl[5:7]}/'
        akhir = con.execute('SELECT MAX(CAST(SUBSTR(nomor, ?) AS INTEGER)) FROM bppb WHERE nomor LIKE ?', (len(awalan) + 1, awalan + '%')).fetchone()[0]
        kepala = dict(nomor=f'{awalan}{(akhir or 0) + 1:04d}', tanggal=tgl, unit=teks(d, 'unit', 'Kode unit').upper(), penerima=teks(d, 'penerima', 'Penerima', wajib=True).upper(),
                      devisi=teks(d, 'devisi', 'Devisi').upper(), keperluan=teks(d, 'keperluan', 'Keperluan', wajib=True), storeman=teks(d, 'storeman', 'Storeman', wajib=True), kunci=kunci, dibuat=sekarang())
        bid = con.execute("""INSERT INTO bppb (nomor,tanggal,unit,penerima,devisi,keperluan,storeman,kunci,dibuat)
            VALUES (:nomor,:tanggal,:unit,:penerima,:devisi,:keperluan,:storeman,:kunci,:dibuat)""", kepala).lastrowid
        con.executemany("""INSERT INTO transaksi (jenis,tanggal,barang_id,qty,no_dok,unit,penerima,devisi,storeman,keperluan,sumber,bppb_id)
            VALUES ('KELUAR',:tanggal,:barang,:qty,:nomor,:unit,:penerima,:devisi,:storeman,:keperluan,'app',:bid)""",
                        [{**kepala, 'barang': b['id'], 'qty': q, 'bid': bid} for b, q in isi])
        return bid


def batalkan_bppb(con, i):
    with tulis(con):
        con.execute('UPDATE bppb SET batal = 1 WHERE id = ?', (i,))
        con.execute('UPDATE transaksi SET batal = 1 WHERE bppb_id = ?', (i,))


def batalkan_masuk(con, i):
    with tulis(con):
        t = con.execute("SELECT * FROM transaksi WHERE id = ? AND sumber = 'app' AND jenis = 'MASUK' AND NOT batal", (i,)).fetchone()
        if not t:
            raise Salah('Hanya barang masuk yang dicatat di aplikasi yang bisa dibatalkan.')
        if _barang(con, t['barang_id'])['akhir'] < t['qty']:
            raise Salah('Tidak bisa dibatalkan karena barangnya sudah dipakai.')
        con.execute('UPDATE transaksi SET batal = 1 WHERE id = ?', (i,))


def simpan_barang(con, d, i=None):
    def batas(k, label):
        s = (d.get(k) or '').strip()
        return None if not s else 0.0 if s == '0' else _batas(s, label)

    def _batas(s, label):
        try:
            return baca_qty(s)
        except Salah:
            raise Salah(f'{label} harus angka, atau dikosongkan.') from None
    isi = dict(lokasi=teks(d, 'lokasi', 'Lokasi'), min=batas('min', 'Stok minimum'), maks=batas('maks', 'Stok maksimum'))
    with tulis(con):
        if i:
            _barang(con, i)
            con.execute('UPDATE barang SET lokasi=:lokasi, min=:min, maks=:maks, diubah=1 WHERE id=:id', {**isi, 'id': i})
            return i
        nama = teks(d, 'nama', 'Nama', wajib=True)
        if con.execute('SELECT 1 FROM barang WHERE kunci = ?', (nama.upper(),)).fetchone():
            raise Salah('Barang dengan nama ini sudah ada.')
        isi |= dict(nama=nama, kunci=nama.upper(), kode=teks(d, 'kode', 'Kode', 40), brand=teks(d, 'brand', 'Brand', 80).upper(),
                    part_no=teks(d, 'part_no', 'Part number', 80), satuan=teks(d, 'satuan', 'Satuan', 20, True).upper())
        return con.execute("""INSERT INTO barang (kunci,nama,kode,brand,part_no,satuan,lokasi,min,maks,diubah,sumber)
            VALUES (:kunci,:nama,:kode,:brand,:part_no,:satuan,:lokasi,:min,:maks,1,'app')""", isi).lastrowid
