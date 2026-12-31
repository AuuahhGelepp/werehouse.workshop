# Gudang GPA (Python)

## Menjalankan di Windows

1. Pasang Python 3.12 atau lebih baru dari python.org. Centang **Add python.exe to PATH** saat memasang.
2. Ekstrak seluruh folder ini, lalu klik dua kali `jalankan.bat`.
3. Browser membuka `http://127.0.0.1:8000`. Pertama kali perlu internet dan sekitar satu menit.

Biarkan jendela hitamnya terbuka selama aplikasi dipakai. Di Mac atau Linux: `python3 -m venv .venv && .venv/bin/pip install -r requirements.txt && .venv/bin/python app.py`.

## Data

- Saat pertama dijalankan, aplikasi membaca Excel di folder `data/` (lembar **DB** dan **TRANSAKSI**), lalu menyimpannya di `data/gudang.db`. Excel aslinya tidak diubah.
- Excel yang lebih baru dimuat lewat menu **Impor Excel**.
- Barang dicocokkan lewat **nama**, sama seperti rumus di Excel.
- Stok akhir = stok awal + masuk − keluar, dihitung dari kolom **Qty**. Stok awal adalah baris bercatatan "Stock Opname untuk stock awal".
- Perlu order = stok di bawah MIN.
- Untuk mencadangkan, tutup aplikasi lalu salin folder `data/`.

## Batas versi ini

- Hanya bisa dibuka di komputer yang menjalankannya, dan belum memakai login.
- Belum ada Work Order, daftar aset, foto, dan katalog, karena datanya tidak ada di Excel ini.

Pengujian: `pip install pytest`, lalu `python -m pytest tests`.
