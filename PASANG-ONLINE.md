# Memasang Gudang GPA di PythonAnywhere

Hasil akhirnya: aplikasi bisa dibuka di `https://NAMA.pythonanywhere.com` dengan login. Ganti `NAMA` di semua langkah dengan nama akun PythonAnywhere Anda.

**Jangan mengunggah Excel atau folder `data/` ke GitHub.** Excel dimuat langsung ke situs pada langkah 6.

## 1. Buat akun

Daftar di pythonanywhere.com. Pada halaman **Account**, tab **System Image**, pastikan yang dipakai adalah **innit**, karena Python 3.13 hanya ada di sana.

## 2. Ambil kode

Buka **Consoles**, pilih **Bash**, lalu jalankan:

```
git clone https://github.com/AuuahhGelepp/werehouse.workshop.git gudang-gpa
mkvirtualenv --python=/usr/bin/python3.13 gudang
pip install -r ~/gudang-gpa/requirements.txt
```

## 3. Buat akun admin

Masih di konsol yang sama:

```
cd ~/gudang-gpa
python akun.py admin
```

Kata `admin` boleh diganti nama lain. Kata sandi minimal 10 karakter dan tidak terlihat saat diketik.

## 4. Buat aplikasi web

Buka **Web**, pilih **Add a new web app**, lalu **Manual configuration** dan **Python 3.13**. Setelah jadi, isi di halaman yang sama:

- **Virtualenv**: `gudang`
- **Force HTTPS**: aktifkan, bila pilihannya tersedia

## 5. Isi berkas WSGI

Klik tautan **WSGI configuration file** di halaman **Web**, hapus seluruh isinya, lalu ganti dengan:

```python
import os
import sys

sys.path.insert(0, '/home/NAMA/gudang-gpa')
os.environ['GUDANG_HOST'] = 'NAMA.pythonanywhere.com'

from hosting import application
```

Simpan, kembali ke halaman **Web**, lalu klik **Reload**.

Waktu aplikasi mengikuti Papua (WIT). Untuk WITA atau WIB, tambahkan sebelum baris terakhir: `os.environ['GUDANG_TZ'] = 'Asia/Makassar'` atau `'Asia/Jakarta'`.

## 6. Muat data

Buka `https://NAMA.pythonanywhere.com` (harus **https**), masuk sebagai admin, lalu muat Excel di menu **Impor Excel**. Setelah itu tambahkan rekan Anda di menu **Pengguna**.

## Perawatan

- **Cadangan:** salin `data/gudang.db` dari halaman **Files** secara berkala. Isinya data perusahaan, jadi simpan di tempat aman.
- **Memperbarui kode:** jalankan `cd ~/gudang-gpa && git pull` di konsol, lalu klik **Reload**. Data tidak terpengaruh.
- **Lupa kata sandi admin:** jalankan `workon gudang`, `cd ~/gudang-gpa`, lalu `python akun.py NAMA_PENGGUNA`.
- **Satu data saja:** data di situs dan di komputer kantor tidak saling tersambung. Setelah situs dipakai, catat semuanya di situs.

## Kalau ada masalah

- **Bad Request:** `GUDANG_HOST` tidak sama dengan alamat situs.
- **"Halaman sudah kedaluwarsa" terus muncul saat masuk:** situs dibuka lewat `http`, bukan `https`.
- **Something went wrong:** buka **Error log** di halaman **Web**.
