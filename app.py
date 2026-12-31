"""Aplikasi web gudang GPA. Jalankan: python app.py"""
import datetime as dt
import io
import os
import re
import secrets
import sys
import threading
import webbrowser
from pathlib import Path

import openpyxl
from flask import Flask, abort, flash, g, jsonify, redirect, render_template, request, send_file, session, url_for

import akun
import gudang

AKAR = Path(__file__).resolve().parent
BULAN = 'Jan Feb Mar Apr Mei Jun Jul Agu Sep Okt Nov Des'.split()
PER_HAL = 100
TANPA_LOGIN = {'login', 'static'}
KHUSUS_ADMIN = {'impor', 'barang_baru', 'bppb_baru', 'pengguna'}  # selain ini, pembaca boleh membuka tetapi tidak boleh mengirim


def buat_app(db=None, host=None):
    """host: alamat situs saat dipasang di hosting. Kosong berarti hanya untuk komputer ini."""
    app = Flask(__name__)
    app.config.update(DB=str(db or AKAR / 'data' / 'gudang.db'), MAX_CONTENT_LENGTH=60 * 2**20,
                      SESSION_COOKIE_SAMESITE='Lax', SESSION_COOKIE_SECURE=bool(host), PERMANENT_SESSION_LIFETIME=dt.timedelta(hours=12),
                      TRUSTED_HOSTS=[host] if host else ['127.0.0.1', 'localhost'])
    gudang.siapkan(app.config['DB'])
    app.secret_key = akun.siapkan(app.config['DB'])

    # ---------- Kerangka ----------
    @app.before_request
    def mulai():
        g.saya = None
        if getattr(request.routing_exception, 'code', None) == 400:
            raise request.routing_exception  # alamat situs tidak dikenal
        if request.endpoint == 'static':
            return
        session.setdefault('token', secrets.token_hex(16))
        if request.method == 'POST' and not secrets.compare_digest(request.form.get('token', '').encode(), session['token'].encode()):
            flash('Halaman sudah kedaluwarsa. Isi ulang lalu kirim lagi.', 'salah')
            return redirect(request.path if request.endpoint in ('masuk', 'bppb_baru', 'impor', 'barang_baru', 'login', 'pengguna') else url_for('dashboard'))
        g.buka = gudang.buka(app.config['DB'])
        g.con = g.buka.__enter__()
        g.saya = g.con.execute('SELECT id, nama, peran FROM pengguna WHERE id = ? AND cap = ?', (session.get('id'), session.get('cap'))).fetchone()
        if request.endpoint in TANPA_LOGIN:
            return
        if not g.saya:
            return redirect(url_for('login'))
        if request.endpoint == 'logout':
            return
        if g.saya['peran'] != 'admin' and (request.endpoint in KHUSUS_ADMIN or request.method not in ('GET', 'HEAD', 'OPTIONS')):
            return render_template('pesan.html', judul='Hanya admin yang bisa melakukan ini'), 403
        if request.endpoint not in ('impor', 'pengguna', 'pengguna_sandi', 'pengguna_hapus') and not satu('SELECT COUNT(*) FROM impor'):
            if g.saya['peran'] != 'admin':
                return render_template('pesan.html', judul='Data belum dimuat. Hubungi admin.')
            return redirect(url_for('impor'))

    @app.teardown_request
    def selesai(_):
        if 'buka' in g:
            g.pop('buka').__exit__(None, None, None)

    @app.after_request
    def pengaman(r):
        r.headers['Content-Security-Policy'] = "default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; font-src 'self'; connect-src 'self'; form-action 'self'; frame-ancestors 'none'; base-uri 'none'"
        r.headers['X-Content-Type-Options'] = 'nosniff'
        if request.endpoint != 'static':
            r.headers['Cache-Control'] = 'no-store'
        return r

    def semua(q, *p):
        return g.con.execute(q, p).fetchall()

    def satu(q, *p):
        return g.con.execute(q, p).fetchone()[0]

    @app.template_filter('n')
    def f_angka(v):
        s = f'{v or 0:,.3f}'.rstrip('0').rstrip('.')
        return s.replace(',', '_').replace('.', ',').replace('_', '.')

    @app.template_filter('tgl')
    def f_tanggal(s):
        return f'{int(s[8:10])} {BULAN[int(s[5:7]) - 1]} {s[:4]}' if s else '-'

    @app.context_processor
    def umum():
        saya = g.get('saya')
        i = g.con.execute('SELECT * FROM impor ORDER BY rowid DESC LIMIT 1').fetchone() if saya else None
        return dict(token=session.get('token'), saya=saya, admin=bool(saya) and saya['peran'] == 'admin', PERAN=akun.PERAN, sandi_min=akun.SANDI_MIN, STATUS=gudang.STATUS, terakhir_impor=i, hari_ini=dt.date.today().isoformat(), kunci=str(gudang.uuid.uuid4()),
                    data_sampai=satu('SELECT MAX(tanggal) FROM transaksi WHERE NOT batal') if i else None)

    def halaman(q, p, urut):
        total = satu(f'SELECT COUNT(*) {q}', *p)
        akhir = max(1, -(-total // PER_HAL))
        hal = min(max(request.args.get('hal', 1, int), 1), akhir)
        args = {k: v for k, v in request.args.items() if k != 'hal'}
        return total, dict(kini=hal, akhir=akhir, ke=lambda h: url_for(request.endpoint, **args, hal=h)), f'{urut} LIMIT {PER_HAL} OFFSET {(hal - 1) * PER_HAL}'

    def cari(kolom):
        """Setiap kata harus ada di salah satu kolom."""
        kata = request.args.get('q', '').split()
        syarat = ' AND '.join('(' + ' OR '.join(f"{k} LIKE ? ESCAPE '\\'" for k in kolom) + ')' for _ in kata) or '1'
        return syarat, [f"%{re.sub(r'([%_\\])', r'\\\1', w)}%" for w in kata for _ in kolom]

    def pilihan(kolom, tabel='barang'):
        return [r[0] for r in semua(f"SELECT DISTINCT {kolom} FROM {tabel} WHERE {kolom} <> '' ORDER BY 1")]

    def unduh(nama, judul, baris):
        buku = openpyxl.Workbook(write_only=True)
        lembar = buku.create_sheet(nama[:31])
        lembar.append(judul)
        for r in baris:
            sel = []
            for v in r:
                c = openpyxl.cell.WriteOnlyCell(lembar, value=v)
                if isinstance(v, str):
                    c.data_type = 's'  # teks yang diawali "=" tidak menjadi rumus
                sel.append(c)
            lembar.append(sel)
        b = io.BytesIO()
        buku.save(b)
        b.seek(0)
        return send_file(b, as_attachment=True, download_name=f'{nama} {dt.date.today()}.xlsx')

    # ---------- Akun ----------
    @app.route('/login', methods=['GET', 'POST'])
    def login():
        if g.saya:
            return redirect(url_for('dashboard'))
        # Di hosting, admin pertama dibuat dari konsol supaya orang asing tidak bisa mendahului.
        pertama = not host and not akun.ada_admin(g.con)
        if request.method == 'POST':
            nama, sandi = request.form.get('nama'), request.form.get('sandi')
            try:
                if pertama:
                    if sandi != request.form.get('ulang'):
                        raise gudang.Salah('Kedua kata sandi tidak sama.')
                    akun.tambah(g.con, nama, sandi, 'admin', pertama=True)
                p = akun.periksa(g.con, nama, sandi)
                session.clear()
                session.permanent = True
                session.update(id=p['id'], cap=p['cap'], token=secrets.token_hex(16))
                return redirect(url_for('dashboard'))
            except gudang.Salah as e:
                flash(str(e), 'salah')
        return render_template('login.html', pertama=pertama)

    @app.post('/logout')
    def logout():
        session.clear()
        return redirect(url_for('login'))

    @app.route('/pengguna', methods=['GET', 'POST'])
    def pengguna():
        if request.method == 'POST':
            try:
                akun.tambah(g.con, request.form.get('nama'), request.form.get('sandi'), request.form.get('peran'))
                flash('Pengguna ditambahkan.', 'ok')
                return redirect(url_for('pengguna'))
            except gudang.Salah as e:
                flash(str(e), 'salah')
        return render_template('pengguna.html', rows=semua('SELECT id, nama, peran FROM pengguna ORDER BY peran, nama'))

    @app.post('/pengguna/<int:i>/sandi')
    def pengguna_sandi(i):
        try:
            akun.ganti_sandi(g.con, i, request.form.get('sandi'))
            flash('Kata sandi diganti. Akun itu harus masuk lagi.', 'ok')
        except gudang.Salah as e:
            flash(str(e), 'salah')
        return redirect(url_for('pengguna'))

    @app.post('/pengguna/<int:i>/hapus')
    def pengguna_hapus(i):
        try:
            akun.hapus(g.con, i, g.saya['id'])
            flash('Pengguna dihapus.', 'ok')
        except gudang.Salah as e:
            flash(str(e), 'salah')
        return redirect(url_for('pengguna'))

    # ---------- Halaman ----------
    @app.get('/')
    def dashboard():
        status = {r[0]: r[1] for r in semua('SELECT status, COUNT(*) FROM stok GROUP BY 1')}
        sampai = satu('SELECT MAX(tanggal) FROM transaksi WHERE NOT batal')
        bulan = [dict(r) for r in semua("""SELECT SUBSTR(tanggal,1,7) AS b, SUM(jenis='MASUK' AND NOT awal) AS masuk, SUM(jenis='KELUAR') AS keluar
            FROM transaksi WHERE NOT batal GROUP BY 1 ORDER BY 1 DESC LIMIT 6""")][::-1]
        for b in bulan:
            b['nama'] = BULAN[int(b['b'][5:]) - 1]
        kelas = semua("SELECT kelas, COUNT(*) AS n FROM stok WHERE kelas <> '' AND status = 'order' GROUP BY 1 ORDER BY 2 DESC, 1 LIMIT 6")
        kini = bulan[-1]
        return render_template('dashboard.html', status=status, total=sum(status.values()), bulan=bulan, kelas=kelas, kini=kini, sampai=sampai,
                               tanpa_min=satu('SELECT COUNT(*) FROM stok WHERE min IS NULL AND akhir > 0'),
                               beda=satu('SELECT COUNT(*) FROM stok WHERE stok_excel IS NOT NULL AND ROUND(stok_excel,3) <> (SELECT ROUND(SUM(CASE jenis WHEN \'MASUK\' THEN qty ELSE -qty END),3) FROM transaksi t WHERE t.barang_id = stok.id AND t.sumber = \'excel\')'),
                               tanpa_gerak=satu("SELECT COUNT(*) FROM stok WHERE status = 'habis' AND terakhir IS NULL"),
                               diam=satu("SELECT COUNT(*) FROM stok WHERE akhir > 0 AND NOT EXISTS (SELECT 1 FROM transaksi t WHERE t.barang_id = stok.id AND t.jenis = 'KELUAR' AND NOT t.batal)"),
                               order=semua("SELECT * FROM stok WHERE status = 'order' ORDER BY kritis DESC, akhir / min, min DESC LIMIT 8"),
                               baru=semua("""SELECT t.*, b.nama, b.satuan FROM transaksi t JOIN barang b ON b.id = t.barang_id
                                   WHERE t.jenis = 'KELUAR' AND NOT t.batal ORDER BY t.tanggal DESC, t.id DESC LIMIT 8"""))

    @app.get('/stok')
    def stok():
        syarat, p = cari(['kode', 'nama', 'brand', 'part_no', 'lokasi'])
        for k in ('status', 'brand', 'kelas'):
            if v := request.args.get(k):
                syarat += f' AND {k} = ?'
                p.append(v)
        if request.args.get('unduh'):
            return unduh('Stok Sparepart', ['Kode', 'Nama', 'Brand', 'Part Number', 'Lokasi', 'Satuan', 'Awal', 'Masuk', 'Keluar', 'Stok Akhir', 'Min', 'Maks', 'Status'],
                         [(*r[:12], gudang.STATUS[r[12]]) for r in semua(f'SELECT kode,nama,brand,part_no,lokasi,satuan,awal,masuk,keluar,akhir,min,maks,status FROM stok WHERE {syarat} ORDER BY nama', *p)])
        total, hal, batas = halaman(f'FROM stok WHERE {syarat}', p, 'ORDER BY nama')
        return render_template('stok.html', rows=semua(f'SELECT * FROM stok WHERE {syarat} {batas}', *p), total=total, hal=hal,
                               semua=satu('SELECT COUNT(*) FROM barang'), brands=pilihan('brand'), kelas=pilihan('kelas'))

    @app.get('/stok/<int:i>')
    def barang(i):
        b = g.con.execute('SELECT * FROM stok WHERE id = ?', (i,)).fetchone() or abort(404)
        rows, saldo = [], 0
        for t in semua('SELECT * FROM transaksi WHERE barang_id = ? AND NOT batal ORDER BY tanggal, awal DESC, jenis DESC, id', i):
            saldo = round(saldo + (t['qty'] if t['jenis'] == 'MASUK' else -t['qty']), 3)
            rows.append({**dict(t), 'saldo': saldo})
        return render_template('barang.html', b=b, rows=rows[::-1])

    @app.post('/stok/<int:i>')
    def barang_ubah(i):
        try:
            gudang.simpan_barang(g.con, request.form, i)
            flash('Lokasi dan batas stok disimpan.', 'ok')
        except gudang.Salah as e:
            flash(str(e), 'salah')
        return redirect(url_for('barang', i=i))

    @app.route('/stok/baru', methods=['GET', 'POST'])
    def barang_baru():
        if request.method == 'POST':
            try:
                i = gudang.simpan_barang(g.con, request.form)
                flash('Barang ditambahkan. Isi stoknya lewat Barang Masuk.', 'ok')
                return redirect(url_for('barang', i=i))
            except gudang.Salah as e:
                flash(str(e), 'salah')
        return render_template('barang_baru.html', f=request.form)

    def daftar(jenis):
        syarat, p = cari(['b.nama', 'b.kode', 't.no_dok', 't.no_po', 't.unit', 't.penerima', 't.storeman', 't.keperluan'])
        syarat += ' AND t.jenis = ? AND NOT t.batal'
        p.append(jenis)
        for k, op in (('dari', '>='), ('sampai', '<=')):
            if v := request.args.get(k):
                syarat += f' AND t.tanggal {op} ?'
                p.append(v)
        return f'FROM transaksi t JOIN barang b ON b.id = t.barang_id WHERE {syarat}', p

    def tampil(templat, jenis, nama, **isi):
        q, p = daftar(jenis)
        if request.args.get('unduh'):
            return unduh(nama, ['Tanggal', 'No Dokumen', 'No PO', 'Kode', 'Nama Barang', 'Qty', 'Satuan', 'Unit', 'Penerima', 'Devisi', 'Storeman', 'Keperluan', 'Catatan'],
                         [tuple(r) for r in semua(f'SELECT t.tanggal,t.no_dok,t.no_po,b.kode,b.nama,t.qty,b.satuan,t.unit,t.penerima,t.devisi,t.storeman,t.keperluan,t.catatan {q} ORDER BY t.tanggal DESC, t.id DESC', *p)])
        total, hal, batas = halaman(q, p, 'ORDER BY t.tanggal DESC, t.id DESC')
        return render_template(templat, rows=semua(f'SELECT t.*, b.nama, b.kode, b.satuan {q} {batas}', *p), total=total, hal=hal, **isi)

    @app.route('/masuk', methods=['GET', 'POST'])
    def masuk():
        if request.method == 'POST':
            try:
                gudang.catat_masuk(g.con, request.form)
                flash('Barang masuk dicatat.', 'ok')
                return redirect(url_for('masuk'))
            except gudang.Salah as e:
                flash(str(e), 'salah')
        pilih = request.form.get('barang_id') or request.args.get('barang', '')
        b = g.con.execute('SELECT id, nama FROM barang WHERE id = ?', (pilih,)).fetchone()
        return tampil('masuk.html', 'MASUK', 'Barang Masuk', f=request.form, pilih=b, storeman=pilihan('storeman', 'transaksi'))

    @app.post('/masuk/<int:i>/batal')
    def masuk_batal(i):
        try:
            gudang.batalkan_masuk(g.con, i)
            flash('Barang masuk dibatalkan.', 'ok')
        except gudang.Salah as e:
            flash(str(e), 'salah')
        return redirect(url_for('masuk'))

    @app.get('/bppb')
    def bppb():
        return tampil('bppb.html', 'KELUAR', 'Register BPPB')

    @app.route('/bppb/baru', methods=['GET', 'POST'])
    def bppb_baru():
        baris = list(zip(request.form.getlist('barang_id'), request.form.getlist('qty')))
        if request.method == 'POST':
            try:
                return redirect(url_for('bppb_cetak', i=gudang.buat_bppb(g.con, request.form, baris)))
            except gudang.Salah as e:
                flash(str(e), 'salah')
        else:
            baris = [(request.args.get('barang', ''), '')]
        isi = [(g.con.execute('SELECT id, nama FROM barang WHERE id = ?', (i,)).fetchone(), q) for i, q in baris] or [(None, '')]
        return render_template('bppb_baru.html', f=request.form, baris=isi, storeman=pilihan('storeman', 'transaksi'), unit=pilihan('unit', 'transaksi'), devisi=pilihan('devisi', 'transaksi'))

    @app.get('/bppb/<int:i>')
    def bppb_cetak(i):
        h = g.con.execute('SELECT * FROM bppb WHERE id = ?', (i,)).fetchone() or abort(404)
        return render_template('bppb_cetak.html', h=h, rows=semua('SELECT t.*, b.nama, b.kode, b.part_no, b.satuan, b.lokasi FROM transaksi t JOIN barang b ON b.id = t.barang_id WHERE bppb_id = ? ORDER BY t.id', i))

    @app.post('/bppb/<int:i>/batal')
    def bppb_batal(i):
        gudang.batalkan_bppb(g.con, i)
        flash('BPPB dibatalkan dan stoknya dikembalikan.', 'ok')
        return redirect(url_for('bppb_cetak', i=i))

    @app.get('/unit')
    def unit():
        syarat, p = cari(['unit'])
        q = f"FROM (SELECT unit, COUNT(*) AS n, COUNT(DISTINCT barang_id) AS barang, MAX(tanggal) AS terakhir FROM transaksi WHERE jenis = 'KELUAR' AND unit <> '' AND NOT batal GROUP BY unit) WHERE {syarat}"
        total, hal, batas = halaman(q, p, 'ORDER BY n DESC, unit')
        return render_template('unit.html', rows=semua(f'SELECT * {q} {batas}', *p), total=total, hal=hal,
                               kosong=satu("SELECT COUNT(*) FROM transaksi WHERE jenis = 'KELUAR' AND unit = '' AND NOT batal"))

    @app.get('/cek')
    def cek():
        qty = semua("""SELECT b.id, b.nama, b.satuan, COUNT(*) FILTER (WHERE ROUND(t.qty_excel,3) <> CASE t.jenis WHEN 'MASUK' THEN t.qty ELSE -t.qty END) AS baris,
              ROUND(SUM(t.qty_excel),3) AS excel, ROUND(SUM(CASE t.jenis WHEN 'MASUK' THEN t.qty ELSE -t.qty END),3) AS hitung
            FROM transaksi t JOIN barang b ON b.id = t.barang_id WHERE t.sumber = 'excel' GROUP BY b.id HAVING baris > 0 ORDER BY ABS(excel - hitung) DESC, b.nama""")
        if request.args.get('unduh'):
            return unduh('Beda Qty dan Transaksi', ['Baris di TRANSAKSI', 'Jenis', 'Tanggal', 'Nama Barang', 'Qty', 'Isi kolom Transaksi', 'Seharusnya'],
                         [tuple(r) for r in semua("""SELECT t.baris, t.jenis, t.tanggal, b.nama, t.qty, t.qty_excel, CASE t.jenis WHEN 'MASUK' THEN t.qty ELSE -t.qty END AS s
                             FROM transaksi t JOIN barang b ON b.id = t.barang_id WHERE t.sumber = 'excel' AND ROUND(t.qty_excel,3) <> s ORDER BY t.baris""")])
        temuan = {}
        for r in semua('SELECT t.*, b.nama FROM temuan t LEFT JOIN barang b ON b.id = t.barang_id ORDER BY t.jenis, t.uraian, b.nama'):
            temuan.setdefault(r['jenis'], []).append(r)
        return render_template('cek.html', qty=qty, ubah=[r for r in qty if r['excel'] != r['hitung']], baris=sum(r['baris'] for r in qty), temuan=temuan,
                               minus=semua("SELECT * FROM stok WHERE status = 'minus' ORDER BY akhir"))

    @app.route('/impor', methods=['GET', 'POST'])
    def impor():
        if request.method == 'POST':
            b = request.files.get('berkas')
            try:
                if not b or not b.filename:
                    raise gudang.Salah('Pilih berkas Excel dulu.')
                t, n = gudang.impor(app.config['DB'], b.stream, b.filename, request.form.get('catatan_app') == 'hapus')
                flash(f'{f_angka(t)} transaksi dan {f_angka(n)} barang dimuat.', 'ok')
                return redirect(url_for('dashboard'))
            except gudang.Salah as e:
                flash(str(e), 'salah')
        return render_template('impor.html', app_n=satu("SELECT COUNT(*) FROM transaksi WHERE sumber = 'app' AND NOT batal"))

    @app.get('/api/barang')
    def api_barang():
        syarat, p = cari(['kode', 'nama', 'part_no'])
        return jsonify([dict(r) for r in semua(f'SELECT id, kode, nama, satuan, lokasi, akhir FROM stok WHERE {syarat} ORDER BY kode = ? DESC, nama LIMIT 8', *p, request.args.get('q', '').strip())])

    @app.errorhandler(404)
    def tidak_ada(_):
        return render_template('pesan.html', judul='Halaman tidak ditemukan'), 404

    return app


def utama():
    db = AKAR / 'data' / 'gudang.db'
    gudang.siapkan(db)
    with gudang.buka(db) as con:
        kosong = not con.execute('SELECT 1 FROM impor').fetchone()
    awal = sorted((AKAR / 'data').glob('*.xlsx'))
    if kosong and awal:
        print(f'Memuat {awal[0].name}, tunggu sebentar...')
        try:
            print('%d transaksi dan %d barang dimuat.' % gudang.impor(db, awal[0], awal[0].name))
        except gudang.Salah as e:
            print('Gagal memuat Excel:', e)
    port = int(os.environ.get('PORT', 8000))
    alamat = f'http://127.0.0.1:{port}'
    print(f'\nGudang GPA berjalan di {alamat}\nBiarkan jendela ini terbuka. Tekan Ctrl+C untuk berhenti.')
    if '--tanpa-browser' not in sys.argv:
        threading.Timer(1, webbrowser.open, [alamat]).start()
    from waitress import serve
    serve(buat_app(db), host='127.0.0.1', port=port)


if __name__ == '__main__':
    utama()
