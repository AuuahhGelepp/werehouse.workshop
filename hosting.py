"""Titik masuk untuk hosting (WSGI). Panduannya ada di PASANG-ONLINE.md."""
import os
import time

# Server hosting biasanya memakai UTC. Tanpa ini, tanggal hari ini di Papua ditolak sampai pukul 09.00.
os.environ['TZ'] = os.environ.get('GUDANG_TZ', 'Asia/Jayapura')
if hasattr(time, 'tzset'):
    time.tzset()

from app import buat_app  # noqa: E402

if not os.environ.get('GUDANG_HOST'):
    raise RuntimeError('Isi GUDANG_HOST dengan alamat situs, misalnya nama.pythonanywhere.com')
application = buat_app(host=os.environ['GUDANG_HOST'])
