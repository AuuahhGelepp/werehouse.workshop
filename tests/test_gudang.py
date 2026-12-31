import datetime as dt
import io
import re
import sys
import threading
import uuid
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).parents[1]))
import app as aplikasi
import gudang

T = ['code', 'Tanggal', 'Material Code', 'Nama Material', 'Qty', 'SATUAN', 'NO GI', 'NO GR/GT/TI ACCURATE', 'Keterangan', 'Keterangan', 'Kode Unit', 'Note', 'Transaksi ']
HARI = dt.datetime(2026, 7, 24)


def excel(transaksi, db=(), judul=T):
    b = openpyxl.Workbook()
    d, t = b.active, b.create_sheet('TRANSAKSI')
    d.title = 'DB'
    d.append(['Item Code', 'DESCRIPTION', 'Satuan', 'LOCATION', 'MIN'])
    for r in db:
        d.append(r)
    t.append(judul)
    for r in transaksi:
        t.append(r)
    f = io.BytesIO()
    b.save(f)
    f.seek(0)
    return f


def baris(kode, nama, qty, trans=None, note=None, gi=None):
    return [kode, HARI, 0, nama, qty, 'PCS', gi, None, None, None, None, note, trans if trans is not None else (qty if kode == 'IN' else -qty)]


@pytest.fixture
def db(tmp_path):
    p = tmp_path / 'g.db'
    gudang.impor(p, excel([baris('IN', 'Baut  m8', 10, note='Stock Opname untuk stock awal'), baris('IN', 'BAUT M8', 5), baris('OUT', 'baut M8', 3), baris('OUT', 'Oli', 1, -209)],
                          [[101, 'BAUT M8', 'PCS', 'RAK 1', 20], [101, 'Oli', 'LTR', None, 'CONTAINER B'], [7, 'Filter', 'PCS', None, 5], [8, 'filter', 'PCS', None, 5]]), 'a.xlsx')
    return p


def stok(p, nama):
    with gudang.buka(p) as c:
        return dict(c.execute('SELECT * FROM stok WHERE kunci = ?', (nama.upper(),)).fetchone())


def form(**k):
    return {'kunci': str(uuid.uuid4()), 'tanggal': dt.date.today().isoformat(), 'storeman': 'Jian', 'penerima': 'Yusuf', 'keperluan': 'uji', **k}


def test_impor(db):
    b = stok(db, 'baut m8')
    assert (b['awal'], b['masuk'], b['keluar'], b['akhir'], b['status']) == (10, 5, 3, 12, 'order')
    assert stok(db, 'filter')['status'] == 'order'
    o = stok(db, 'oli')
    assert (o['akhir'], o['stok_excel'], o['min'], o['status']) == (-1, -209, None, 'minus')
    with gudang.buka(db) as c:
        assert {r[0] for r in c.execute('SELECT jenis FROM temuan')} == {'nama_ganda', 'kode_ganda'}


def test_impor_gagal_tidak_merusak_data(db):
    for f in (io.BytesIO(b'bukan excel'), excel([]), excel([baris('IN', 'x', 1)], judul=['a'] * 13)):
        with pytest.raises(gudang.Salah):
            gudang.impor(db, f, 'b.xlsx')
    assert stok(db, 'baut m8')['akhir'] == 12


def test_impor_ulang_mempertahankan_catatan_aplikasi(db):
    i = stok(db, 'baut m8')['id']
    with gudang.buka(db) as c:
        gudang.buat_bppb(c, form(), [(i, '2')])
        gudang.simpan_barang(c, {'lokasi': 'RAK 9', 'min': '1'}, i)
    baru = lambda: excel([baris('IN', 'BAUT M8', 50)], [[101, 'BAUT M8', 'PCS', 'RAK 1', 20]])
    gudang.impor(db, baru(), 'b.xlsx')
    b = stok(db, 'baut m8')
    assert (b['id'], b['akhir'], b['lokasi'], b['min']) == (i, 48, 'RAK 9', 1)
    gudang.impor(db, baru(), 'b.xlsx', hapus_app=True)
    assert stok(db, 'baut m8')['akhir'] == 50
    assert len(list((db.parent / 'cadangan').glob('*.db'))) >= 1


def test_bppb(db):
    i = stok(db, 'baut m8')['id']
    f = form()
    with gudang.buka(db) as c:
        a = gudang.buat_bppb(c, f, [(i, '2,5'), ('', '')])
        assert gudang.buat_bppb(c, f, [(i, '2,5')]) == a  # klik ganda
        assert stok(db, 'baut m8')['akhir'] == 9.5
        for isi in ([(i, '5'), (i, '5')], [(i, '0')], [(i, '1.000,5')], [('', '3')], []):
            with pytest.raises(gudang.Salah):
                gudang.buat_bppb(c, form(), isi)
        b = gudang.buat_bppb(c, form(), [(i, '1')])
        no = [r[0][-4:] for r in c.execute('SELECT nomor FROM bppb ORDER BY id')]
        assert no == ['0001', '0002']
        gudang.batalkan_bppb(c, a)
        gudang.batalkan_bppb(c, b)
    assert stok(db, 'baut m8')['akhir'] == 12


def test_pengambilan_bersamaan(db):
    i, hasil = stok(db, 'baut m8')['id'], []

    def ambil():
        with gudang.buka(db) as c:
            try:
                hasil.append(gudang.buat_bppb(c, form(), [(i, '5')]))
            except gudang.Salah:
                hasil.append(None)
    u = [threading.Thread(target=ambil) for _ in range(8)]
    [t.start() for t in u]
    [t.join() for t in u]
    assert sum(h is not None for h in hasil) == 2 and stok(db, 'baut m8')['akhir'] == 2


def test_masuk_dan_batal(db):
    i = stok(db, 'oli')['id']
    with gudang.buka(db) as c:
        gudang.catat_masuk(c, form(barang_id=i, qty='5'))
        t = c.execute("SELECT id FROM transaksi WHERE sumber='app'").fetchone()[0]
        gudang.buat_bppb(c, form(), [(i, '4')])
        with pytest.raises(gudang.Salah):
            gudang.batalkan_masuk(c, t)
        with pytest.raises(gudang.Salah):
            gudang.batalkan_masuk(c, 1)  # dari Excel
        with pytest.raises(gudang.Salah):
            gudang.catat_masuk(c, form(barang_id=i, qty='1', tanggal='2999-01-01'))


def test_halaman(db):
    k = aplikasi.buat_app(db).test_client()
    url = dict(base_url='http://localhost')
    i = stok(db, 'baut m8')['id']
    for u in ('/', '/stok', '/stok?q=baut+rak&status=order', '/stok?q=%25', f'/stok/{i}', '/stok/baru', '/masuk', '/bppb', '/bppb/baru', '/unit', '/cek', '/impor', '/stok?unduh=1', '/bppb?unduh=1', '/masuk?unduh=1', '/cek?unduh=1', '/stok?hal=999'):
        assert k.get(u, **url).status_code == 200, u
    assert k.get('/', base_url='http://jahat.example').status_code == 400
    assert k.post('/bppb/baru', data=form(barang_id=i, qty='1'), **url).status_code == 302 and stok(db, 'baut m8')['akhir'] == 12  # tanpa token
    token = re.search(r'name="token" value="(\w+)"', k.get('/bppb/baru', **url).text)[1]
    r = k.post('/bppb/baru', data=form(barang_id=i, qty='1', penerima='<script>x', token=token), follow_redirects=True, **url)
    assert 'BPPB/GDG/' in r.text and '&lt;SCRIPT&gt;' in r.text and stok(db, 'baut m8')['akhir'] == 11
    assert k.get('/stok/99999', **url).status_code == 404
