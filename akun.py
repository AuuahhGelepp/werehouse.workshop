"""Akun dan login. Tidak bergantung pada Flask.

Membuat admin atau mengganti sandinya dari konsol: python akun.py NAMA
"""
import re
import secrets
import time
from pathlib import Path

from werkzeug.security import check_password_hash, generate_password_hash

import gudang

SKEMA = """
CREATE TABLE IF NOT EXISTS pengguna (
  id INTEGER PRIMARY KEY, nama TEXT NOT NULL UNIQUE, sandi TEXT NOT NULL,
  peran TEXT NOT NULL CHECK (peran IN ('admin','pembaca')), cap TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS percobaan (nama TEXT NOT NULL, waktu REAL NOT NULL);
CREATE TABLE IF NOT EXISTS pengaturan (nama TEXT PRIMARY KEY, isi TEXT NOT NULL);
"""
PERAN = {'admin': 'Admin', 'pembaca': 'Pembaca'}
MAKS_GAGAL, JENDELA = 10, 15 * 60
SANDI_MIN = 10
_PALSU = generate_password_hash(secrets.token_hex(16))


def siapkan(path):
    """Membuat tabel akun, lalu mengembalikan kunci sesi yang tetap sama setelah aplikasi dimulai ulang."""
    with gudang.buka(path) as con:
        con.executescript(f'BEGIN IMMEDIATE;{SKEMA}COMMIT;')
        con.execute("INSERT OR IGNORE INTO pengaturan VALUES ('kunci_sesi', ?)", (secrets.token_hex(32),))
        return con.execute("SELECT isi FROM pengaturan WHERE nama = 'kunci_sesi'").fetchone()[0]


def ada_admin(con):
    return con.execute("SELECT 1 FROM pengguna WHERE peran = 'admin'").fetchone() is not None


def baca_nama(s):
    s = (s or '').strip().lower()
    if not re.fullmatch(r'[a-z0-9._-]{3,30}', s):
        raise gudang.Salah('Nama pengguna harus 3-30 karakter: huruf, angka, titik, garis bawah, atau strip.')
    return s


def acak(sandi):
    sandi = sandi or ''
    if not SANDI_MIN <= len(sandi) <= 200:
        raise gudang.Salah(f'Kata sandi harus {SANDI_MIN}-200 karakter.')
    return generate_password_hash(sandi)


def tambah(con, nama, sandi, peran, pertama=False):
    nama, sandi = baca_nama(nama), acak(sandi)
    if peran not in PERAN:
        raise gudang.Salah('Pilih peran.')
    with gudang.tulis(con):
        if pertama and ada_admin(con):
            raise gudang.Salah('Admin sudah ada. Silakan masuk.')
        if con.execute('SELECT 1 FROM pengguna WHERE nama = ?', (nama,)).fetchone():
            raise gudang.Salah('Nama pengguna ini sudah dipakai.')
        con.execute('INSERT INTO pengguna (nama,sandi,peran,cap) VALUES (?,?,?,?)', (nama, sandi, peran, secrets.token_hex(16)))


def ganti_sandi(con, i, sandi):
    """Cap ikut berganti, jadi semua sesi lama akun ini langsung keluar."""
    if not con.execute('UPDATE pengguna SET sandi = ?, cap = ? WHERE id = ?', (acak(sandi), secrets.token_hex(16), i)).rowcount:
        raise gudang.Salah('Pengguna tidak ditemukan.')


def hapus(con, i, pelaku):
    if i == pelaku:
        raise gudang.Salah('Akun yang sedang dipakai tidak bisa dihapus.')
    with gudang.tulis(con):
        con.execute('DELETE FROM pengguna WHERE id = ?', (i,))
        if not ada_admin(con):
            raise gudang.Salah('Harus ada minimal satu admin.')


def periksa(con, nama, sandi):
    """Mengembalikan pengguna bila cocok. Percobaan dicatat dulu agar tebakan serentak tetap terhitung."""
    nama, kini = (nama or '').strip().lower()[:30], time.time()
    with gudang.tulis(con):
        con.execute('DELETE FROM percobaan WHERE waktu < ?', (kini - JENDELA,))
        gagal = con.execute('SELECT COUNT(*) FROM percobaan WHERE nama = ?', (nama,)).fetchone()[0]
        if gagal < MAKS_GAGAL:
            con.execute('INSERT INTO percobaan VALUES (?,?)', (nama, kini))
    if gagal >= MAKS_GAGAL:
        raise gudang.Salah('Terlalu banyak percobaan. Coba lagi 15 menit lagi.')
    p = con.execute('SELECT * FROM pengguna WHERE nama = ?', (nama,)).fetchone()
    if not check_password_hash(p['sandi'] if p else _PALSU, (sandi or '')[:200]) or not p:
        raise gudang.Salah('Nama pengguna atau kata sandi salah.')
    con.execute('DELETE FROM percobaan WHERE nama = ?', (nama,))
    return p


def utama(nama):
    from getpass import getpass
    path = Path(__file__).resolve().parent / 'data' / 'gudang.db'
    gudang.siapkan(path)
    siapkan(path)
    try:
        nama = baca_nama(nama)
        sandi = getpass('Kata sandi baru (tidak terlihat saat diketik): ')
        if sandi != getpass('Ulangi kata sandi: '):
            raise gudang.Salah('Kedua kata sandi tidak sama.')
        with gudang.buka(path) as con:
            p = con.execute('SELECT * FROM pengguna WHERE nama = ?', (nama,)).fetchone()
            if p:
                ganti_sandi(con, p['id'], sandi)
                con.execute('DELETE FROM percobaan WHERE nama = ?', (nama,))
                print(f'Kata sandi {nama} ({PERAN[p["peran"]]}) sudah diganti.')
            else:
                tambah(con, nama, sandi, 'admin')
                print(f'Admin {nama} sudah dibuat.')
    except gudang.Salah as e:
        raise SystemExit(f'Gagal: {e}') from None


if __name__ == '__main__':
    import sys
    if len(sys.argv) != 2:
        raise SystemExit('Cara pakai: python akun.py NAMA')
    utama(sys.argv[1])
