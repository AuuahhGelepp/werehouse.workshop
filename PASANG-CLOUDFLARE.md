# Gudang GPA di Cloudflare

Versi Cloudflare ada di folder `cloudflare/` dan diatur oleh `wrangler.jsonc`. Setiap push ke GitHub memasang versi terbaru secara otomatis dengan perintah `npx wrangler deploy`.

**Jangan mengunggah Excel ke GitHub.** Excel dimuat lewat menu **Impor Excel** di situsnya.

## Pemasangan pertama

1. Tunggu build di Cloudflare selesai tanpa error.
2. Di dashboard Cloudflare, buka Worker ini, lalu **Settings → Variables and Secrets → Add**. Pilih jenis **Secret**, isi nama `KODE_AWAL` dan kode rahasia minimal 12 karakter, lalu **Deploy**.
3. Buka alamat situsnya (`...workers.dev`). Buat akun admin memakai kode tadi.
4. Muat Excel di menu **Impor Excel**, lalu tambahkan rekan di menu **Pengguna**.
5. Hapus `KODE_AWAL` dari pengaturan Cloudflare. Siapa pun yang tahu kode ini bisa membuat akun admin.

Lupa kata sandi admin: isi lagi `KODE_AWAL`, buka `/#/admin` di situsnya, lalu hapus lagi kodenya.

## Data

- Data disimpan di Cloudflare (Durable Object berisi SQLite), bukan di GitHub. **Menghapus Worker ini berarti menghapus semua datanya.**
- Data ini tidak tersambung dengan versi Python (`jalankan.bat`). Pakai salah satu saja untuk mencatat.
- Untuk cadangan, unduh **Register BPPB**, **Barang Masuk**, dan **Stok Sparepart** secara berkala.
- Waktu mengikuti Papua (WIT).

## Pengujian

Perlu Node 22 atau lebih baru. Buat berkas `.dev.vars` berisi `KODE_AWAL=kode-uji-lokal-123`, lalu jalankan di dua terminal:

```
npx wrangler dev --port 8787 --persist-to .wrangler/uji
node --test cloudflare/tests/uji.mjs
```

Tes ini perlu data kosong. Hapus folder `.wrangler/uji` sebelum mengulang.
