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
import akun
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


URL = dict(base_url='http://localhost')
SANDI = 'sandi-uji-123'


def kirim(k, ke, dari=None, url=URL, **data):
    token = re.search(r'name="token" value="(\w+)"', k.get(dari or ke, **url).text)[1]
    return k.post(ke, data={'token': token, **data}, **url)


def masuk_sebagai(app, db, peran, url=URL):
    with gudang.buka(db) as c:
        akun.tambah(c, peran, SANDI, peran)
    k = app.test_client()
    assert kirim(k, '/login', url=url, nama=peran, sandi=SANDI).location == '/'
    return k


def test_tanpa_login_semua_tertutup(db):
    app = aplikasi.buat_app(db)
    k = app.test_client()
    n = 0
    for r in app.url_map.iter_rules():
        if r.endpoint in aplikasi.TANPA_LOGIN:
            continue
        u = r.rule.replace('<int:i>', '1')
        if 'GET' in r.methods:
            assert k.get(u, **URL).location == '/login', u
            n += 1
        if 'POST' in r.methods:
            assert kirim(k, u, '/login').location == '/login', u
            n += 1
    assert n > 15
    assert k.get('/static/gaya.css', **URL).status_code == 200


def test_pembaca_hanya_melihat(db):
    app = aplikasi.buat_app(db)
    masuk_sebagai(app, db, 'admin')
    k = masuk_sebagai(app, db, 'pembaca')
    i = stok(db, 'baut m8')['id']
    for u in ('/', '/stok', f'/stok/{i}', '/masuk', '/bppb', '/unit', '/cek', '/stok?unduh=1', '/api/barang?q=baut'):
        r = k.get(u, **URL)
        assert r.status_code == 200, u
        if r.mimetype == 'text/html':
            assert re.findall(r'<form[^>]*method="post"[^>]*action="([^"]*)"', r.text) == ['/logout'] and r.text.count('method="post"') == 1, u
    for u in ('/impor', '/stok/baru', '/bppb/baru', '/pengguna'):
        assert k.get(u, **URL).status_code == 403, u
    for r in app.url_map.iter_rules():
        if 'POST' in r.methods and r.endpoint not in ('login', 'logout'):
            u = r.rule.replace('<int:i>', '1')
            assert kirim(k, u, '/', **form(barang_id=i, qty='1')).status_code == 403, u
    assert stok(db, 'baut m8')['akhir'] == 12


def test_admin_pertama(db):
    lokal, online = aplikasi.buat_app(db), aplikasi.buat_app(db, host='situs.example')
    url = dict(base_url='https://situs.example')
    k = online.test_client()
    assert 'Buat akun admin' not in k.get('/login', **url).text
    kirim(k, '/login', url=url, nama='penyusup', sandi=SANDI, ulang=SANDI)
    with gudang.buka(db) as c:
        assert not akun.ada_admin(c)
    k = lokal.test_client()
    assert 'tidak sama' in kirim(k, '/login', nama='bos', sandi=SANDI, ulang='lain').text
    assert kirim(k, '/login', nama='bos', sandi=SANDI, ulang=SANDI).location == '/'
    assert 'Buat akun admin' not in lokal.test_client().get('/login', **URL).text
    with gudang.buka(db) as c, pytest.raises(gudang.Salah):
        akun.tambah(c, 'kedua', SANDI, 'admin', pertama=True)


def test_hosting(db):
    app = aplikasi.buat_app(db, host='situs.example')
    url = dict(base_url='https://situs.example')
    k = masuk_sebagai(app, db, 'admin', url)
    assert k.get('/', base_url='https://jahat.example').status_code == 400
    r = app.test_client().get('/login', **url)
    assert all(x in r.headers['Set-Cookie'] for x in ('Secure', 'HttpOnly', 'SameSite=Lax')) and r.headers['Cache-Control'] == 'no-store'
    # proses lain, atau setelah dimulai ulang, tetap mengenali sesi yang sama
    lain = aplikasi.buat_app(db, host='situs.example')
    assert lain.secret_key == app.secret_key


def test_sesi_dan_pengguna(db):
    app = aplikasi.buat_app(db)
    a, p = masuk_sebagai(app, db, 'admin'), masuk_sebagai(app, db, 'pembaca')
    with gudang.buka(db) as c:
        ids = {r['nama']: r['id'] for r in c.execute('SELECT * FROM pengguna')}
        assert SANDI not in str([tuple(r) for r in c.execute('SELECT * FROM pengguna')])
    kirim(a, f'/pengguna/{ids["pembaca"]}/sandi', '/pengguna', sandi='sandi-baru-456')
    assert p.get('/', **URL).location == '/login'
    assert kirim(p, '/login', nama='Pembaca', sandi='sandi-baru-456').location == '/'
    kirim(a, f'/pengguna/{ids["admin"]}/hapus', '/pengguna')
    assert a.get('/', **URL).status_code == 200
    kirim(a, f'/pengguna/{ids["pembaca"]}/hapus', '/pengguna')
    assert p.get('/', **URL).location == '/login'
    assert 'sudah dipakai' in kirim(a, '/pengguna', nama='ADMIN', sandi=SANDI, peran='pembaca').text
    assert '10-200' in kirim(a, '/pengguna', nama='baru', sandi='pendek', peran='pembaca').text
    assert kirim(a, '/logout', '/').location == '/login' and a.get('/', **URL).location == '/login'


def test_batas_percobaan(db, monkeypatch):
    monkeypatch.setattr(akun, 'MAKS_GAGAL', 3)
    app = aplikasi.buat_app(db)
    masuk_sebagai(app, db, 'admin')
    k = app.test_client()
    for _ in range(3):
        assert 'sandi salah' in kirim(k, '/login', nama='admin', sandi='x').text
    assert 'Terlalu banyak' in kirim(k, '/login', nama='admin', sandi=SANDI).text
    with gudang.buka(db) as c:
        c.execute('UPDATE percobaan SET waktu = waktu - ?', (akun.JENDELA + 1,))
    assert kirim(k, '/login', nama='admin', sandi=SANDI).location == '/'


def test_belum_ada_data(tmp_path):
    p = tmp_path / 'kosong.db'
    app = aplikasi.buat_app(p)
    a, b = masuk_sebagai(app, p, 'admin'), masuk_sebagai(app, p, 'pembaca')
    assert a.get('/', **URL).location == '/impor' and a.get('/impor', **URL).status_code == 200
    assert 'Data belum dimuat' in b.get('/', **URL).text


def test_halaman(db):
    app = aplikasi.buat_app(db)
    k, url = masuk_sebagai(app, db, 'admin'), URL
    i = stok(db, 'baut m8')['id']
    for u in ('/', '/stok', '/stok?q=baut+rak&status=order', '/stok?q=%25', f'/stok/{i}', '/stok/baru', '/masuk', '/bppb', '/bppb/baru', '/unit', '/cek', '/impor', '/pengguna', '/stok?unduh=1', '/bppb?unduh=1', '/masuk?unduh=1', '/cek?unduh=1', '/stok?hal=999'):
        assert k.get(u, **url).status_code == 200, u
    assert k.get('/', base_url='http://jahat.example').status_code == 400
    assert k.post('/bppb/baru', data=form(barang_id=i, qty='1'), **url).status_code == 302 and stok(db, 'baut m8')['akhir'] == 12  # tanpa token
    token = re.search(r'name="token" value="(\w+)"', k.get('/bppb/baru', **url).text)[1]
    r = k.post('/bppb/baru', data=form(barang_id=i, qty='1', penerima='<script>x', token=token), follow_redirects=True, **url)
    assert 'BPPB/GDG/' in r.text and '&lt;SCRIPT&gt;' in r.text and stok(db, 'baut m8')['akhir'] == 11
    assert k.get('/stok/99999', **url).status_code == 404
