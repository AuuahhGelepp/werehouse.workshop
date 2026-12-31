// Tampilan Gudang GPA. Data dimuat sekali, lalu dihitung di browser.
import { PERAN, SANDI_MIN, STATUS, Salah, bacaExcel, bacaNama, bangun, bongkar, bulat, cocok, hariIni, kartu, kemas, stokExcel } from './inti.js';
import { buatXlsx } from './xlsx.js';

const $ = (s, a = document) => a.querySelector(s), $$ = (s, a = document) => [...a.querySelectorAll(s)];
const BULAN = 'Jan Feb Mar Apr Mei Jun Jul Agu Sep Okt Nov Des'.split(' '), PER_HAL = 100;
const S = { saya: null, m: null, app: null, impor: null, excel: null, versi: null, pesan: null };

// ---------- HTML aman: semua nilai di-escape kecuali hasil h`` ----------
class Html { constructor(s) { this.s = s; } toString() { return this.s; } }
const aman = v => v instanceof Html ? v.s : Array.isArray(v) ? v.map(aman).join('') : v === null || v === undefined || v === false ? '' : String(v).replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const h = (s, ...v) => new Html(s.reduce((a, b, i) => a + aman(v[i - 1]) + b));
const n = v => (v ?? 0).toLocaleString('id-ID', { maximumFractionDigits: 3 });
const isian = v => v === null || v === undefined ? '' : String(v).replace('.', ',');
const tgl = s => s ? `${+s.slice(8, 10)} ${BULAN[+s.slice(5, 7) - 1]} ${s.slice(0, 4)}` : '-';
const judulkan = s => s.toLowerCase().replace(/\p{L}+/gu, w => w[0].toUpperCase() + w.slice(1));
const ke = (hal, p = {}) => { const q = new URLSearchParams(Object.entries(p).filter(([, v]) => v !== '' && v !== null && v !== undefined)).toString(); return `#/${hal}${q ? '?' + q : ''}`; };
const keBarang = b => ke('barang', { b: b.kunci ?? b });
const admin = () => S.saya?.peran === 'admin';

const IKON = {
  grafik: 'M5 20v-8M12 20V4M19 20v-5', kotak: 'M12 3l8 4.5v9L12 21l-8-4.5v-9zM4 7.5l8 4.5 8-4.5M12 12v9', masuk: 'M12 4v11M7 10l5 5 5-5M4 20h16', berkas: 'M7 4h10v17H7zM10 2h4v4h-4zM10 11h4M10 15h4',
  pena: 'M4 20l1-4L16 5l3 3L8 19zM14 20h6', truk: 'M2 6h12v10H2zM14 10h4l4 3v3h-8zM6 19a2 2 0 100-4 2 2 0 000 4M18 19a2 2 0 100-4 2 2 0 000 4', cek: 'M12 3a9 9 0 100 18 9 9 0 000-18M12 8v5M12 16v.5',
  unggah: 'M12 16V4M7 9l5-5 5 5M4 20h16', ok: 'M12 3a9 9 0 100 18 9 9 0 000-18M8 12l3 3 5-6', orang: 'M12 4a4 4 0 100 8 4 4 0 000-8M4 21c0-4 3-6 8-6s8 2 8 6', jam: 'M12 3a9 9 0 100 18 9 9 0 000-18M12 7v5l3 2' };
const ikon = i => h`<svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="${IKON[i]}"/></svg>`;
const kepala = (i, judul, ket, aksi) => h`<div class="kepala"><span class="kotak-ikon">${ikon(i)}</span><div><h1>${judul}</h1><p>${ket}</p></div><div class="aksi">${aksi}</div></div>`;
const lencana = s => h`<span class="lencana ${s}">${STATUS[s]}</span>`;
const pilih = (nama, label, isi, semua, kini) => h`<select name="${nama}" aria-label="${label}"><option value="">${semua}</option>${isi.map(([k, l]) => h`<option value="${k}"${k === kini ? h` selected` : ''}>${l}</option>`)}</select>`;
const daftarIsi = (id, isi) => h`<datalist id="${id}">${isi.map(v => h`<option value="${v}">`)}</datalist>`;
const kosong = (k, t) => h`<tr><td colspan="${k}">${t}</td></tr>`;
const unik = (isi, k) => [...new Set(isi.map(x => x[k]).filter(Boolean))].sort();
const barangInput = b => h`<div class="cari-barang"><input type="hidden" name="barang" value="${b?.kunci}"><input type="text" value="${b?.nama}" placeholder="Ketik nama, kode, atau part number" autocomplete="off" aria-label="Barang"><ul hidden></ul></div>`;
const tombolUnduh = h`<button class="tombol" type="button" data-unduh>Unduh Excel</button>`;
function bagiHal(isi, hal, p) {
  const akhir = Math.max(1, Math.ceil(isi.length / PER_HAL)), kini = Math.min(Math.max(+p.hal || 1, 1), akhir);
  const tautan = (k, t) => h`<a class="tombol" href="${ke(hal, { ...p, hal: k })}">${t}</a>`;
  return [isi.slice((kini - 1) * PER_HAL, kini * PER_HAL), akhir > 1 && h`<nav class="hal" aria-label="Halaman">${kini > 1 && tautan(kini - 1, 'Sebelumnya')}<span>Halaman ${kini} dari ${akhir}</span>${kini < akhir && tautan(kini + 1, 'Berikutnya')}</nav>`];
}

// ---------- Server ----------
async function api(alamat, isi) {
  let r, j;
  const kirim = isi === undefined ? {} : { method: 'POST', body: typeof isi === 'string' ? isi : JSON.stringify(isi) };
  try { r = await fetch('/api/' + alamat, { cache: 'no-store', ...kirim }); } catch { throw new Salah('Tidak bisa terhubung. Periksa internet Anda.'); }
  if (r.ok && r.headers.get('Content-Type') === 'text/plain') return r.text();
  try { j = await r.json(); } catch { throw new Salah('Server tidak menjawab dengan benar. Coba lagi.'); }
  if (r.status === 401) { keluarkan(); location.hash = '#/login'; }
  if (!r.ok) throw new Salah(j.salah ?? 'Terjadi kesalahan.');
  return j;
}
function keluarkan() { Object.assign(S, { saya: null, m: null, app: null, impor: null, excel: null, versi: null }); }
async function segarkan() {
  const d = await api('data' + (S.versi === null ? '' : '?versi=' + S.versi));
  if (d.sama) return;
  if (d.impor && d.impor.id !== S.impor?.id) S.excel = await bongkar(await api('excel?id=' + d.impor.id));
  Object.assign(S, { app: d, impor: d.impor, versi: d.versi, m: d.impor ? bangun(S.excel, d) : null });
}
/** Kata sandi tidak pernah dikirim; yang dikirim adalah hasil PBKDF2-nya. */
async function olahSandi(nama, sandi, baru) {
  if (baru && sandi.length < SANDI_MIN) throw new Salah(`Kata sandi minimal ${SANDI_MIN} karakter.`);
  const e = new TextEncoder(), k = await crypto.subtle.importKey('raw', e.encode(sandi), 'PBKDF2', false, ['deriveBits']);
  const b = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: e.encode('gudang-gpa|' + nama.trim().toLowerCase()), iterations: 600000 }, k, 256);
  return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, '0')).join('');
}
const tampilPesan = (t, jenis = 'salah') => { $('#pesan').innerHTML = t ? h`<p class="pesan ${jenis}" role="${jenis === 'salah' ? 'alert' : 'status'}">${t}</p>` : ''; if (t && jenis === 'salah') scrollTo(0, 0); };

/** Menangani pengiriman formulir: tombol dikunci, kesalahan ditampilkan, isian tidak hilang. */
function saatKirim(f, kerja) {
  f?.addEventListener('submit', async e => {
    e.preventDefault();
    if (f.dataset.tanya && !confirm(f.dataset.tanya)) return;
    const t = $$('button', f);
    t.forEach(x => x.disabled = true); tampilPesan('');
    try { await kerja(Object.fromEntries(new FormData(f)), f); } catch (x) { if (!(x instanceof Salah)) console.error(x); tampilPesan(x instanceof Salah ? x.message : 'Terjadi kesalahan. Coba lagi.'); }
    t.forEach(x => x.disabled = false);
  });
}
/** Pindah halaman setelah berhasil menyimpan. */
async function selesai(pesan, tujuan) { S.pesan = [pesan, 'ok']; if (!tujuan || tujuan === location.hash) await tampil(); else location.hash = tujuan; }

// ---------- Halaman ----------
const HAL = {};
const loginForm = (judul, ket, isi, tombol) => h`<form class="kartu isian login" id="f"><h1>${judul}</h1>${ket && h`<p class="ket">${ket}</p>`}<label>Nama pengguna<input name="nama" autocomplete="username" autocapitalize="none" maxlength="30" required autofocus></label>${isi}<button class="tombol utama">${tombol}</button></form>`;

HAL.login = {
  judul: 'Masuk', bebas: true,
  async isi() {
    this.info = await api('saya');
    if (!this.info.adaAdmin) return HAL.admin.isi.call(HAL.admin);
    return h`${loginForm('Masuk', '', h`<label>Kata sandi<input type="password" name="sandi" autocomplete="current-password" required></label>`, 'Masuk')}${this.info.adaKode && h`<p class="ket" style="text-align:center"><a href="#/admin">Pulihkan akun admin dengan kode awal</a></p>`}`;
  },
  pasang() {
    if (!this.info.adaAdmin) return HAL.admin.pasang();
    saatKirim($('#f'), async d => { await api('login', { nama: d.nama, sandi: await olahSandi(d.nama, d.sandi) }); await mulai(); });
  },
};
HAL.admin = {
  judul: 'Akun admin', bebas: true,
  async isi() {
    const i = await api('saya');
    if (!i.adaKode) return h`<div class="kartu"><h1>Pemasangan belum selesai</h1><p>Di dashboard Cloudflare, buka Worker ini, lalu <b>Settings → Variables and Secrets → Add</b>. Pilih jenis <b>Secret</b>, isi nama <b>KODE_AWAL</b> dengan kode rahasia minimal 12 karakter, lalu tekan <b>Deploy</b>. Setelah itu muat ulang halaman ini.</p></div>`;
    return loginForm(i.adaAdmin ? 'Pulihkan akun admin' : 'Buat akun admin', i.adaAdmin ? 'Isi nama admin yang lupa kata sandinya, atau nama baru.' : 'Belum ada akun. Admin bisa mencatat barang, mengimpor Excel, dan menambah pengguna lain.',
      h`<label>Kata sandi baru (minimal ${SANDI_MIN} karakter)<input type="password" name="sandi" autocomplete="new-password" minlength="${SANDI_MIN}" required></label><label>Ulangi kata sandi<input type="password" name="ulang" autocomplete="new-password" required></label><label>Kode awal (KODE_AWAL di Cloudflare)<input type="password" name="kode" autocomplete="off" required></label>`, 'Simpan');
  },
  pasang() {
    saatKirim($('#f'), async d => {
      if (d.sandi !== d.ulang) throw new Salah('Kedua kata sandi tidak sama.');
      const nama = bacaNama(d.nama);
      await api('admin', { nama, kode: d.kode, sandi: await olahSandi(nama, d.sandi, true) }); await mulai();
    });
  },
};

HAL[''] = {
  judul: 'Dashboard',
  isi() {
    const semua = S.m.urutNama, t = S.m.transaksi, st = { aman: 0, order: 0, habis: 0, minus: 0 }, per = {}, kelas = {};
    for (const b of semua) { st[b.status]++; if (b.status === 'order' && b.kelas) kelas[b.kelas] = (kelas[b.kelas] ?? 0) + 1; }
    for (const x of t) { const b = per[x.tanggal.slice(0, 7)] ??= { masuk: 0, keluar: 0 }; if (x.jenis === 'KELUAR') b.keluar++; else if (!x.awal) b.masuk++; }
    const bulan = Object.keys(per).sort().slice(-6).map(b => ({ b, nama: BULAN[+b.slice(5) - 1], ...per[b] })), kini = bulan.at(-1), sampai = t[0].tanggal, total = semua.length, persen = total || 1;
    const maks = Math.max(1, ...bulan.flatMap(b => [b.masuk, b.keluar])), topKelas = Object.entries(kelas).sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1)).slice(0, 6), awal = t.filter(x => x.awal).at(-1);
    const hit = f => semua.filter(f).length, beda = hit(b => b.stok_excel !== null && b.stok_excel !== b.hitung_excel), diam = hit(b => b.akhir > 0 && !b.transaksi.some(x => x.jenis === 'KELUAR'));
    const order = semua.filter(b => b.status === 'order').sort((a, b) => b.kritis - a.kritis || a.akhir / a.min - b.akhir / b.min || b.min - a.min).slice(0, 8);
    let geser = 0;
    const donat = [['aman', '#16a34a'], ['order', '#f59e0b'], ['habis', '#dc2626'], ['minus', '#475569']].map(([k, w]) => { const v = st[k] / persen * 100, o = geser; geser += v; return v > 0 && h`<circle r="46" cx="60" cy="60" pathLength="100" stroke="${w}" stroke-dasharray="${Math.max(v - 0.6, 0.3)} 100" stroke-dashoffset="${-o}"><title>${STATUS[k]}: ${n(st[k])}</title></circle>`; });
    return h`<h1 class="sr">Dashboard Gudang</h1><section class="kpi">${[['biru', 'kotak', 'Total Item', total, ''], ['hijau', 'ok', 'Stok Aman', st.aman, 'aman'], ['oranye', 'jam', 'Perlu Order', st.order, 'order'], ['merah', 'cek', 'Habis', st.habis, 'habis']].map(([w, i, j, v, s]) => h`<a class="${w}" href="${ke('stok', { status: s })}"><span>${ikon(i)}</span><div>${j}<strong>${n(v)}</strong>${s && h`<em>${n(Math.round(v / persen * 1000) / 10)}%</em>`}</div></a>`)}</section>
    <section class="angka"><a href="${ke('bppb', { dari: kini.b + '-01' })}"><small>Barang keluar ${kini.nama}</small><strong>${n(kini.keluar)}</strong>transaksi s.d. ${tgl(sampai)}</a><a href="${ke('masuk', { dari: kini.b + '-01' })}"><small>Barang masuk ${kini.nama}</small><strong>${n(kini.masuk)}</strong>transaksi s.d. ${tgl(sampai)}</a>
      <div><small>Belum pernah keluar</small><strong>${n(diam)}</strong>item masih ada stok</div><a href="#/cek"><small>Perlu dicek</small><strong class="m">${n(beda + st.minus)}</strong>${n(beda)} beda dengan Excel, ${n(st.minus)} minus</a></section>
    <section class="grid tiga"><div class="kartu"><h2>Transaksi per bulan</h2><p class="legenda"><i style="background:#1d6ff2"></i>Masuk <i style="background:#e8710a"></i>Keluar</p>
      <div class="batang">${bulan.map(b => h`<div title="${b.nama}: ${n(b.masuk)} masuk, ${n(b.keluar)} keluar"><div class="pasang"><i style="height:${b.masuk / maks * 100}%;background:#1d6ff2"><span>${n(b.masuk)}</span></i><i style="height:${b.keluar / maks * 100}%;background:#e8710a"><span>${n(b.keluar)}</span></i></div>${b.nama}</div>`)}</div>
      <p class="ket">${awal && `Stok opname awal ${tgl(awal.tanggal)} tidak dihitung sebagai barang masuk. `}${kini.nama} baru sampai tanggal ${+sampai.slice(8)}.</p></div>
    <div class="kartu"><h2>Status stok</h2><div class="donat"><svg viewBox="0 0 120 120" role="img" aria-label="Status stok seluruh item">${donat}<text x="60" y="62">${n(total)}</text><text x="60" y="76" class="k">item</text></svg><ul>${Object.keys(STATUS).map(k => h`<li><a href="${ke('stok', { status: k })}"><i class="t ${k}"></i>${STATUS[k]}</a><b>${n(st[k])}</b></li>`)}</ul></div>
      <p class="ket">${n(hit(b => b.min === null && b.akhir > 0))} item berstok belum punya stok minimum, jadi selalu terbaca Aman. ${n(hit(b => b.status === 'habis' && !b.terakhir))} item Habis belum punya transaksi sama sekali.</p></div>
    <div class="kartu"><h2>Perlu order per kelas</h2><div class="datar">${topKelas.length ? topKelas.map(([k, v]) => h`<a href="${ke('stok', { status: 'order', kelas: k })}"><span>${judulkan(k)}</span><i><b style="width:${v / topKelas[0][1] * 100}%"></b></i>${v}</a>`) : h`<p>Tidak ada.</p>`}</div></div></section>
    <section class="grid dua"><div class="kartu tabel"><h2>Di bawah stok minimum <a href="${ke('stok', { status: 'order' })}">Lihat semua</a></h2><table><thead><tr><th>Barang</th><th class="k">Stok</th><th class="k">Min</th><th>Status</th></tr></thead><tbody>${order.map(r => h`<tr><td><a href="${keBarang(r)}">${r.nama}</a>${r.kritis ? h` <span class="lencana minus">Kritis</span>` : ''}</td><td class="k">${n(r.akhir)}</td><td class="k">${n(r.min)}</td><td>${lencana(r.status)}</td></tr>`)}</tbody></table></div>
    <div class="kartu tabel"><h2>Barang keluar terbaru <a href="#/bppb">Lihat semua</a></h2><table><thead><tr><th>Tanggal</th><th>Barang</th><th class="k">Qty</th><th>No dokumen</th></tr></thead><tbody>${t.filter(x => x.jenis === 'KELUAR').slice(0, 8).map(r => h`<tr><td class="s">${tgl(r.tanggal)}</td><td><a href="${keBarang(r.b)}">${r.b.nama}</a></td><td class="k">${n(r.qty)} ${r.b.satuan}</td><td class="mono">${r.no_dok || '-'}</td></tr>`)}</tbody></table></div></section>`;
  },
};

HAL.stok = {
  judul: 'Stok Sparepart',
  isi(p) {
    const c = cocok(p.q), semua = S.m.urutNama;
    const isi = semua.filter(b => (!p.status || b.status === p.status) && (!p.brand || b.brand === p.brand) && (!p.kelas || b.kelas === p.kelas) && c(b.kode, b.nama, b.brand, b.part_no, b.lokasi));
    this.unduh = () => ['Stok Sparepart', ['Kode', 'Nama', 'Brand', 'Part Number', 'Lokasi', 'Satuan', 'Awal', 'Masuk', 'Keluar', 'Stok Akhir', 'Min', 'Maks', 'Status'], isi.map(b => [b.kode, b.nama, b.brand, b.part_no, b.lokasi, b.satuan, bulat(b.awal), bulat(b.masuk), bulat(b.keluar), b.akhir, b.min, b.maks, STATUS[b.status]])];
    const [rows, nav] = bagiHal(isi, 'stok', p), sama = k => unik(semua, k).map(v => [v, v]);
    return h`${kepala('kotak', 'Stok Sparepart', `${n(isi.length)} dari ${n(semua.length)} item · stok akhir = stok awal + masuk − keluar`, h`${admin() && h`<a class="tombol" href="#/barang-baru">Tambah barang</a>`}${tombolUnduh}`)}
    <form class="saring" data-otomatis><input type="search" name="q" value="${p.q}" placeholder="Cari kode, nama, brand, lokasi" aria-label="Cari">${pilih('status', 'Status', Object.entries(STATUS), 'Semua status', p.status)}${pilih('brand', 'Brand', sama('brand'), 'Semua brand', p.brand)}${pilih('kelas', 'Kelas', sama('kelas'), 'Semua kelas', p.kelas)}<button class="tombol">Cari</button></form>
    <div class="kartu gulung"><table><thead><tr><th>Kode</th><th>Nama sparepart / material</th><th>Brand</th><th>Lokasi</th><th>Sat.</th><th class="k">Awal</th><th class="k">Masuk</th><th class="k">Keluar</th><th class="k">Akhir</th><th class="k">Min</th><th>Status</th></tr></thead><tbody>${rows.length ? rows.map(r => h`<tr><td class="mono">${r.kode || '-'}</td><td><a href="${keBarang(r)}">${r.nama}</a></td><td>${r.brand || '-'}</td><td class="mono">${r.lokasi || '-'}</td><td>${r.satuan}</td><td class="k">${n(r.awal)}</td><td class="k">${n(r.masuk)}</td><td class="k">${n(r.keluar)}</td><td class="k"><b>${n(r.akhir)}</b></td><td class="k">${r.min === null ? '-' : n(r.min)}</td><td>${lencana(r.status)}</td></tr>`) : kosong(11, 'Tidak ada barang yang cocok.')}</tbody></table></div>${nav}`;
  },
};

HAL.barang = {
  judul: 'Kartu stok',
  isi(p) {
    const b = S.m.barang.get(p.b);
    if (!b) return HAL.hilang.isi();
    this.b = b;
    const batas = (k, l) => h`<label>${l}<input name="${k}" inputmode="decimal" value="${isian(b[k])}"></label>`;
    return h`${kepala('kotak', b.nama, `Kode ${b.kode || '-'} · ${b.brand || 'tanpa brand'} · part number ${b.part_no || '-'}`, admin() && h`<a class="tombol utama" href="${ke('bppb-baru', { b: b.kunci })}">Keluarkan</a><a class="tombol" href="${ke('masuk', { b: b.kunci })}">Catat masuk</a>`)}
    <section class="angka"><div><small>Stok akhir</small><strong class="${b.akhir < 0 ? 'm' : ''}">${n(b.akhir)}</strong>${b.satuan} ${lencana(b.status)}</div><div><small>Stok awal</small><strong>${n(b.awal)}</strong>opname</div><div><small>Masuk</small><strong>${n(b.masuk)}</strong>${b.satuan}</div><div><small>Keluar</small><strong>${n(b.keluar)}</strong>${b.satuan}</div></section>
    ${admin() && h`<form class="kartu isian baris" id="f"><label>Lokasi<input name="lokasi" value="${b.lokasi}" maxlength="200"></label>${batas('min', 'Stok minimum')}${batas('maks', 'Stok maksimum')}<button class="tombol">Simpan</button></form>`}
    <div class="kartu gulung"><h2>Kartu stok</h2><table><thead><tr><th>Tanggal</th><th>Jenis</th><th class="k">Qty</th><th class="k">Saldo</th><th>No dokumen</th><th>Unit</th><th>Penerima</th><th>Keterangan</th></tr></thead><tbody>${b.transaksi.length ? kartu(b).map(r => h`<tr><td class="s">${tgl(r.tanggal)}</td><td>${r.awal ? 'Stok awal' : judulkan(r.jenis)}</td><td class="k">${r.jenis === 'MASUK' ? '+' : '−'}${n(r.qty)}</td><td class="k"><b>${n(r.saldo)}</b></td><td class="mono">${noDok(r, r.no_dok || r.no_po)}</td><td>${r.unit || '-'}</td><td>${r.penerima || '-'}</td><td>${r.keperluan || r.catatan || '-'}</td></tr>`) : kosong(8, 'Belum ada transaksi.')}</tbody></table></div>`;
  },
  pasang() { saatKirim($('#f'), async d => { await api('barang/ubah', { ...d, barang: this.b.kunci }); await selesai('Lokasi dan batas stok disimpan.'); }); },
};
const noDok = (r, t = r.no_dok) => r.bppb_id ? h`<a href="${ke('bppb-lihat', { id: r.bppb_id })}">${r.no_dok}</a>` : t || '-';

HAL['barang-baru'] = {
  judul: 'Tambah barang', admin: true,
  isi: () => h`${kepala('kotak', 'Tambah barang', 'Untuk barang yang belum ada di daftar stok')}<form class="kartu isian" id="f">${[['nama', 'Nama', 1], ['kode', 'Kode'], ['brand', 'Brand'], ['part_no', 'Part number'], ['satuan', 'Satuan', 1], ['lokasi', 'Lokasi'], ['min', 'Stok minimum'], ['maks', 'Stok maksimum']].map(([k, l, w]) => h`<label>${l}<input name="${k}"${w ? h` required` : ''}></label>`)}<button class="tombol utama">Simpan</button></form>`,
  pasang() { saatKirim($('#f'), async d => { const r = await api('barang', d); await selesai('Barang ditambahkan. Isi stoknya lewat Barang Masuk.', keBarang(r)); }); },
};

function daftar(p, jenis, nama, hal) {
  const c = cocok(p.q), isi = S.m.transaksi.filter(t => t.jenis === jenis && (!p.dari || t.tanggal >= p.dari) && (!p.sampai || t.tanggal <= p.sampai) && c(t.b.nama, t.b.kode, t.no_dok, t.no_po, t.unit, t.penerima, t.storeman, t.keperluan));
  const unduh = () => [nama, ['Tanggal', 'No Dokumen', 'No PO', 'Kode', 'Nama Barang', 'Qty', 'Satuan', 'Unit', 'Penerima', 'Devisi', 'Storeman', 'Keperluan', 'Catatan'], isi.map(t => [t.tanggal, t.no_dok, t.no_po, t.b.kode, t.b.nama, t.qty, t.b.satuan, t.unit, t.penerima, t.devisi, t.storeman, t.keperluan, t.catatan])];
  const saring = ket => h`<form class="saring"><input type="search" name="q" value="${p.q}" placeholder="${ket}" aria-label="Cari"><label>Dari<input type="date" name="dari" value="${p.dari}"></label><label>Sampai<input type="date" name="sampai" value="${p.sampai}"></label><button class="tombol">Cari</button></form>`;
  return { isi, unduh, saring, bagi: bagiHal(isi, hal, p) };
}

HAL.masuk = {
  judul: 'Barang Masuk',
  isi(p) {
    const d = daftar(p, 'MASUK', 'Barang Masuk', 'masuk'), [rows, nav] = d.bagi;
    this.unduh = d.unduh; this.kunci = crypto.randomUUID();
    return h`${kepala('masuk', 'Barang Masuk', `${n(d.isi.length)} transaksi, termasuk stok opname awal`, tombolUnduh)}
    ${admin() && h`<form class="kartu isian" id="f"><h2>Catat barang masuk</h2><label class="lebar">Barang${barangInput(S.m.barang.get(p.b))}</label><label>Jumlah<input name="qty" inputmode="decimal" required></label><label>Tanggal<input type="date" name="tanggal" required max="${hariIni()}" value="${hariIni()}"></label><label>Nomor GR<input name="no_dok"></label><label>Nomor PO<input name="no_po"></label><label>Storeman<input name="storeman" list="l-storeman" required></label><label>Catatan<input name="catatan"></label><button class="tombol utama">Simpan</button></form>${daftarIsi('l-storeman', unik(S.m.transaksi, 'storeman'))}`}
    ${d.saring('Cari barang, GR, PO')}<div class="kartu gulung"><table><thead><tr><th>Tanggal</th><th>Barang</th><th class="k">Qty</th><th>No GR</th><th>No PO</th><th>Catatan</th><th><span class="sr">Tindakan</span></th></tr></thead><tbody>${rows.length ? rows.map(r => h`<tr><td class="s">${tgl(r.tanggal)}</td><td><a href="${keBarang(r.b)}">${r.b.nama}</a></td><td class="k">${n(r.qty)} ${r.b.satuan}</td><td class="mono">${r.no_dok || '-'}</td><td class="mono">${r.no_po || '-'}</td><td>${r.catatan || '-'}</td><td>${admin() && r.app && h`<form data-batal="${r.id}" data-tanya="Batalkan barang masuk ini?"><button class="tombol kecil">Batalkan</button></form>`}</td></tr>`) : kosong(7, 'Tidak ada yang cocok.')}</tbody></table></div>${nav}`;
  },
  pasang() {
    saatKirim($('#f'), async d => { await api('masuk', { ...d, kunci: this.kunci }); await selesai('Barang masuk dicatat.', '#/masuk'); });
    $$('[data-batal]').forEach(f => saatKirim(f, async () => { await api('masuk/batal', { id: +f.dataset.batal }); await selesai('Barang masuk dibatalkan.'); }));
  },
};

HAL.bppb = {
  judul: 'Register BPPB',
  isi(p) {
    const d = daftar(p, 'KELUAR', 'Register BPPB', 'bppb'), [rows, nav] = d.bagi;
    this.unduh = d.unduh;
    return h`${kepala('berkas', 'Register BPPB', `${n(d.isi.length)} barang keluar`, h`${admin() && h`<a class="tombol utama" href="#/bppb-baru">Buat BPPB</a>`}${tombolUnduh}`)}${d.saring('Cari barang, nomor, unit, penerima')}
    <div class="kartu gulung"><table><thead><tr><th>Tanggal</th><th>No BPPB / GI</th><th>Barang</th><th class="k">Qty</th><th>Unit</th><th>Penerima</th><th>Storeman</th><th>Keperluan</th></tr></thead><tbody>${rows.length ? rows.map(r => h`<tr><td class="s">${tgl(r.tanggal)}</td><td class="mono">${noDok(r)}</td><td><a href="${keBarang(r.b)}">${r.b.nama}</a></td><td class="k">${n(r.qty)} ${r.b.satuan}</td><td>${r.unit || '-'}</td><td>${r.penerima || '-'}</td><td>${r.storeman || '-'}</td><td>${r.keperluan || '-'}</td></tr>`) : kosong(8, 'Tidak ada yang cocok.')}</tbody></table></div>${nav}`;
  },
};

const barisBarang = b => h`<div class="item">${barangInput(b)}<input name="qty" inputmode="decimal" placeholder="Jumlah" aria-label="Jumlah"><button type="button" class="tombol hapus">Hapus</button></div>`;
HAL['bppb-baru'] = {
  judul: 'Buat BPPB', admin: true,
  isi(p) {
    this.kunci = crypto.randomUUID();
    return h`${kepala('pena', 'Buat BPPB', 'Stok langsung berkurang saat disimpan')}<form class="kartu isian" id="f"><label>Tanggal<input type="date" name="tanggal" required max="${hariIni()}" value="${hariIni()}"></label><label>Penerima<input name="penerima" required></label><label>Storeman<input name="storeman" list="l-storeman" required></label><label>Kode unit<input name="unit" list="l-unit"></label><label>Devisi<input name="devisi" list="l-devisi"></label><label>Keperluan<input name="keperluan" required></label>
    <fieldset class="lebar"><legend>Barang</legend><div id="baris">${barisBarang(S.m.barang.get(p.b))}</div><button type="button" class="tombol" id="tambah">Tambah barang</button></fieldset><button class="tombol utama">Simpan dan lihat BPPB</button></form>${['storeman', 'unit', 'devisi'].map(k => daftarIsi('l-' + k, unik(S.m.transaksi, k)))}`;
  },
  pasang() {
    const baris = $('#baris');
    $('#tambah').onclick = () => { baris.insertAdjacentHTML('beforeend', barisBarang()); const b = baris.lastElementChild; pasangCari($('.cari-barang', b)); $('input[type=text]', b).focus(); };
    baris.onclick = e => { if (!e.target.matches('.hapus')) return; if (baris.children.length > 1) e.target.closest('.item').remove(); else $$('input', baris).forEach(i => i.value = ''); };
    saatKirim($('#f'), async (d, f) => {
      const isi = $$('.item', f).map(i => { const [k, t, q] = $$('input', i).map(x => x.value.trim()); if (t && !k) throw new Salah(`Pilih "${t}" dari daftar yang muncul saat mengetik.`); return [k, q]; });
      const r = await api('bppb', { ...d, barang: undefined, qty: undefined, baris: isi, kunci: this.kunci });
      await selesai('BPPB disimpan.', ke('bppb-lihat', { id: r.id }));
    });
  },
};
HAL['bppb-lihat'] = {
  judul: 'BPPB',
  isi(p) {
    const b = this.b = S.app.bppb.find(x => x.id === +p.id);
    if (!b) return HAL.hilang.isi();
    const rows = S.app.transaksi.filter(t => t.bppb_id === b.id).map(t => ({ ...t, b: S.m.barang.get(t.barang) }));
    return h`<div class="aksi layar"><button class="tombol utama" id="cetak">Cetak</button><a class="tombol" href="#/bppb">Kembali</a>${admin() && !b.batal && h`<form id="f" data-tanya="Batalkan BPPB ini? Stoknya akan dikembalikan."><button class="tombol">Batalkan</button></form>`}</div>
    <article class="kertas"><header><div><b>GLOBAL PAPUA ABADI</b><br>Gudang Sparepart, MTC Workshop</div><div><h1>BPPB</h1><span class="mono">${b.nomor}</span></div></header>${b.batal ? h`<p class="pesan salah">DIBATALKAN</p>` : ''}
    <dl><dt>Tanggal</dt><dd>${tgl(b.tanggal)}</dd><dt>Unit</dt><dd>${b.unit || '-'}</dd><dt>Devisi</dt><dd>${b.devisi || '-'}</dd><dt>Keperluan</dt><dd>${b.keperluan}</dd></dl>
    <table><thead><tr><th>No</th><th>Kode</th><th>Nama barang</th><th>Lokasi</th><th class="k">Qty</th><th>Sat.</th></tr></thead><tbody>${rows.map((r, i) => h`<tr><td>${i + 1}</td><td class="mono">${r.b?.kode || '-'}</td><td>${r.b?.nama ?? r.nama}</td><td>${r.b?.lokasi || '-'}</td><td class="k">${n(r.qty)}</td><td>${r.b?.satuan ?? r.satuan}</td></tr>`)}</tbody></table>
    <div class="ttd">${[['Penerima', b.penerima], ['Storeman', b.storeman], ['Disetujui', '']].map(([a, x]) => h`<div>${a}<span>${x}</span></div>`)}</div></article>`;
  },
  pasang() { $('#cetak')?.addEventListener('click', () => print()); saatKirim($('#f'), async () => { await api('bppb/batal', { id: this.b.id }); await selesai('BPPB dibatalkan dan stoknya dikembalikan.'); }); },
};

HAL.unit = {
  judul: 'Pemakaian Unit',
  isi(p) {
    const u = new Map(), c = cocok(p.q), keluar = S.m.transaksi.filter(t => t.jenis === 'KELUAR');
    for (const t of keluar) if (t.unit) { const x = u.get(t.unit) ?? { unit: t.unit, n: 0, b: new Set(), terakhir: t.tanggal }; x.n++; x.b.add(t.barang); u.set(t.unit, x); }
    const isi = [...u.values()].filter(x => c(x.unit)).sort((a, b) => b.n - a.n || (a.unit < b.unit ? -1 : 1)), [rows, nav] = bagiHal(isi, 'unit', p);
    return h`${kepala('truk', 'Pemakaian Unit', `${n(isi.length)} kode unit · ${n(keluar.filter(t => !t.unit).length)} barang keluar tidak mencantumkan unit`)}<form class="saring"><input type="search" name="q" value="${p.q}" placeholder="Cari kode unit" aria-label="Cari"><button class="tombol">Cari</button></form>
    <div class="kartu gulung"><table><thead><tr><th>Unit</th><th class="k">Barang keluar</th><th class="k">Jenis barang</th><th>Terakhir</th></tr></thead><tbody>${rows.length ? rows.map(r => h`<tr><td><a href="${ke('bppb', { q: r.unit })}">${r.unit}</a></td><td class="k">${n(r.n)}</td><td class="k">${n(r.b.size)}</td><td>${tgl(r.terakhir)}</td></tr>`) : kosong(4, 'Tidak ada yang cocok.')}</tbody></table></div>${nav}`;
  },
};

HAL.cek = {
  judul: 'Cek Data',
  isi() {
    const seharusnya = t => t.jenis === 'MASUK' ? t.qty : -t.qty, salah = S.excel.transaksi.filter(t => bulat(t.qty_excel) !== bulat(seharusnya(t))), per = Map.groupBy(salah, t => t.barang);
    const ubah = [...per.keys()].map(k => S.m.barang.get(k)).filter(b => b.stok_excel !== b.hitung_excel).sort((a, b) => Math.abs(b.stok_excel - b.hitung_excel) - Math.abs(a.stok_excel - a.hitung_excel) || (a.nama < b.nama ? -1 : 1));
    const minus = S.m.urutNama.filter(b => b.status === 'minus').sort((a, b) => a.akhir - b.akhir), temuan = Map.groupBy(S.m.temuan, t => t[0]);
    this.unduh = () => ['Beda Qty dan Transaksi', ['Baris di TRANSAKSI', 'Jenis', 'Tanggal', 'Nama Barang', 'Qty', 'Isi kolom Transaksi', 'Seharusnya'], salah.map(t => [t.baris, t.jenis, t.tanggal, S.m.barang.get(t.barang).nama, t.qty, t.qty_excel, seharusnya(t)])];
    return h`${kepala('cek', 'Cek Data', 'Hal di Excel yang perlu diperiksa orang gudang', h`<button class="tombol" type="button" data-unduh>Unduh baris bermasalah</button>`)}
    <div class="kartu gulung"><h2>Kolom Transaksi tidak sama dengan Qty: ${n(salah.length)} baris</h2><p>Di lembar TRANSAKSI, kolom "Transaksi" seharusnya sama dengan Qty (minus untuk OUT). Pada baris ini isinya berbeda. Stok di Excel dihitung dari kolom itu, jadi stok ${n(ubah.length)} barang berbeda. Aplikasi ini menghitung dari <b>Qty</b>.</p>
    <table><thead><tr><th>Barang</th><th class="k">Baris</th><th class="k">Stok di Excel</th><th class="k">Dihitung dari Qty</th><th class="k">Selisih</th></tr></thead><tbody>${ubah.slice(0, 100).map(b => h`<tr><td><a href="${keBarang(b)}">${b.nama}</a></td><td class="k">${per.get(b.kunci).length}</td><td class="k">${n(b.stok_excel)}</td><td class="k"><b>${n(b.hitung_excel)}</b></td><td class="k">${n(bulat(b.hitung_excel - b.stok_excel))}</td></tr>`)}</tbody></table>${ubah.length > 100 && h`<p>Menampilkan 100 selisih terbesar. Rincian per baris ada di berkas unduhan.</p>`}</div>
    <div class="kartu gulung"><h2>Stok minus: ${n(minus.length)} barang</h2><table><thead><tr><th>Barang</th><th class="k">Awal</th><th class="k">Masuk</th><th class="k">Keluar</th><th class="k">Akhir</th></tr></thead><tbody>${minus.map(b => h`<tr><td><a href="${keBarang(b)}">${b.nama}</a></td><td class="k">${n(b.awal)}</td><td class="k">${n(b.masuk)}</td><td class="k">${n(b.keluar)}</td><td class="k"><b>${n(b.akhir)}</b></td></tr>`)}</tbody></table></div>
    ${[['kembar', 'Kemungkinan tercatat dua kali'], ['kode_ganda', 'Satu kode dipakai beberapa barang'], ['nama_ganda', 'Nama tertulis lebih dari sekali di DB'], ['tak_ada_db', 'Ada di transaksi, tidak ada di DB'], ['dilewati', 'Baris yang tidak bisa dibaca']].map(([k, j]) => temuan.has(k) && h`<details class="kartu gulung"><summary>${j}: ${n(temuan.get(k).length)}</summary><table><tbody>${temuan.get(k).map(([, b, u]) => h`<tr><td>${S.m.barang.has(b) ? h`<a href="${keBarang(b)}">${S.m.barang.get(b).nama}</a>` : '-'}</td><td>${u}</td></tr>`)}</tbody></table></details>`)}`;
  },
};

HAL.impor = {
  judul: 'Impor Excel', admin: true, tanpaData: true,
  isi() {
    const a = S.app.transaksi.filter(t => !t.batal).length;
    return h`${kepala('unggah', 'Impor Excel', 'Mengganti data dengan isi lembar DB dan TRANSAKSI')}<form class="kartu isian" id="f"><label class="lebar">Berkas .xlsx<input type="file" name="berkas" accept=".xlsx" required></label>
    ${a > 0 && h`<fieldset class="lebar"><legend>${n(a)} transaksi dicatat di aplikasi ini</legend><label class="radio"><input type="radio" name="catatan" value="simpan" checked>Belum ada di Excel, pertahankan</label><label class="radio"><input type="radio" name="catatan" value="hapus">Sudah disalin ke Excel, hapus dari aplikasi agar tidak terhitung dua kali</label></fieldset>`}
    <button class="tombol utama">Muat</button><p class="lebar ket" id="langkah" role="status">Excel dibaca di komputer Anda. Yang disimpan di server hanya isi lembar DB dan TRANSAKSI. Untuk berjaga-jaga, unduh dulu Register BPPB dan Barang Masuk.</p></form>`;
  },
  pasang() {
    saatKirim($('#f'), async d => {
      const kata = t => { $('#langkah').textContent = t; };
      kata('Membaca Excel, tunggu sebentar...');
      const x = await bacaExcel(await d.berkas.arrayBuffer()), s = await kemas(x), id = crypto.randomUUID(), BAGIAN = 1_400_000, bagian = Math.ceil(s.length / BAGIAN);
      for (let i = 0; i < bagian; i++) { kata(`Mengirim ${i + 1} dari ${bagian}...`); await api(`impor/bagian?id=${id}&n=${i}`, s.slice(i * BAGIAN, (i + 1) * BAGIAN)); }
      kata('Menyimpan...');
      await api('impor', { id, bagian, berkas: d.berkas.name.slice(-200), stok: stokExcel(x), hapus: d.catatan === 'hapus' });
      await selesai(`${n(x.transaksi.length)} transaksi dan ${n(x.barang.length)} barang dimuat.`, '#/');
    });
  },
};

HAL.pengguna = {
  judul: 'Pengguna', admin: true, tanpaData: true,
  async isi() {
    const rows = this.rows = await api('pengguna'), sandi = SANDI_MIN;
    return h`${kepala('orang', 'Pengguna', 'Admin bisa mencatat dan mengimpor. Pembaca hanya bisa melihat dan mengunduh.')}<form class="kartu isian" id="f"><h2>Tambah pengguna</h2><label>Nama pengguna<input name="nama" autocomplete="off" autocapitalize="none" maxlength="30" required></label><label>Kata sandi (minimal ${sandi} karakter)<input type="password" name="sandi" autocomplete="new-password" minlength="${sandi}" required></label><label>Peran<select name="peran"><option value="pembaca">Pembaca</option><option value="admin">Admin</option></select></label><button class="tombol utama">Tambah</button></form>
    <div class="kartu gulung"><h2>Daftar pengguna</h2><table><thead><tr><th>Nama</th><th>Peran</th><th>Ganti kata sandi</th><th><span class="sr">Tindakan</span></th></tr></thead><tbody>${rows.map(r => h`<tr><td>${r.nama}${r.id === S.saya.id && ' (Anda)'}</td><td>${PERAN[r.peran]}</td><td><form class="saring" data-sandi="${r.id}"><input type="password" name="sandi" aria-label="Kata sandi baru untuk ${r.nama}" placeholder="Kata sandi baru" autocomplete="new-password" minlength="${sandi}" required><button class="tombol kecil">Ganti</button></form></td><td>${r.id !== S.saya.id && h`<form data-hapus="${r.id}" data-tanya="Hapus pengguna ${r.nama}?"><button class="tombol kecil">Hapus</button></form>`}</td></tr>`)}</tbody></table></div>`;
  },
  pasang() {
    saatKirim($('#f'), async d => { const nama = bacaNama(d.nama); await api('pengguna', { nama, peran: d.peran, sandi: await olahSandi(nama, d.sandi, true) }); await selesai('Pengguna ditambahkan.'); });
    $$('[data-sandi]').forEach(f => saatKirim(f, async d => { const r = this.rows.find(x => x.id === +f.dataset.sandi); await api('pengguna/sandi', { id: r.id, sandi: await olahSandi(r.nama, d.sandi, true) }); await selesai('Kata sandi diganti. Akun itu harus masuk lagi.'); }));
    $$('[data-hapus]').forEach(f => saatKirim(f, async () => { await api('pengguna/hapus', { id: +f.dataset.hapus }); await selesai('Pengguna dihapus.'); }));
  },
};
HAL.hilang = { judul: 'Tidak ditemukan', tanpaData: true, isi: () => h`<h1>Halaman tidak ditemukan</h1><p><a href="#/">Kembali ke dashboard</a></p>` };

// ---------- Pencarian barang saat mengetik. Pemindai barcode (kode lalu Enter) juga berfungsi. ----------
function pasangCari(kotak) {
  const [id, teks] = $$('input', kotak), daftar = $('ul', kotak);
  const pilihBarang = b => { id.value = b.kunci; teks.value = b.nama; daftar.hidden = true; };
  const cari = () => {
    const q = teks.value.trim(), c = cocok(q);
    if (!q) { daftar.hidden = true; return []; }
    const r = [...S.m.urutNama.filter(b => b.kode === q), ...S.m.urutNama.filter(b => b.kode !== q && c(b.kode, b.nama, b.part_no))].slice(0, 8);
    daftar.innerHTML = r.length ? r.map(b => h`<li><button type="button">${b.nama}<small>${b.kode || 'tanpa kode'} · stok ${n(b.akhir)} ${b.satuan}${b.lokasi && ' · ' + b.lokasi}</small></button></li>`).join('') : '<li>Tidak ada yang cocok</li>';
    $$('button', daftar).forEach((t, i) => { t.onclick = () => pilihBarang(r[i]); });
    daftar.hidden = false;
    return r;
  };
  teks.addEventListener('input', () => { id.value = ''; cari(); });
  teks.addEventListener('keydown', e => {
    if (e.key === 'Escape') daftar.hidden = true;
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const q = teks.value.trim(), r = cari(), tepat = r.filter(b => b.kode === q);
    if (tepat.length === 1) pilihBarang(tepat[0]); else if (r.length === 1) pilihBarang(r[0]);
  });
  kotak.addEventListener('focusout', e => { if (!kotak.contains(e.relatedTarget)) setTimeout(() => { daftar.hidden = true; }, 150); });
}

// ---------- Kerangka ----------
const MENU = [['Gudang', [['', 'grafik', 'Dashboard Gudang'], ['bppb', 'berkas', 'Register BPPB'], ['bppb-baru', 'pena', 'Buat BPPB'], ['stok', 'kotak', 'Stok Sparepart'], ['masuk', 'masuk', 'Barang Masuk']]], ['Data', [['unit', 'truk', 'Pemakaian Unit'], ['cek', 'cek', 'Cek Data'], ['impor', 'unggah', 'Impor Excel'], ['pengguna', 'orang', 'Pengguna']]]];
const INDUK = { barang: 'stok', 'barang-baru': 'stok', 'bppb-lihat': 'bppb' };
function gambarMenu(hal) {
  $('#menu').innerHTML = S.saya ? h`<nav aria-label="Menu utama">${MENU.map(([j, isi]) => h`<h2>${j}</h2>${isi.filter(([k]) => admin() || !HAL[k].admin).map(([k, i, l]) => h`<a href="#/${k}"${(INDUK[hal] ?? hal) === k ? h` aria-current="page"` : ''}>${ikon(i)}${l}</a>`)}`)}</nav><form class="saya" id="keluar"><span>${S.saya.nama} · ${PERAN[S.saya.peran]}</span><button class="tombol kecil">Keluar</button></form>` : '';
  saatKirim($('#keluar'), async () => { await api('logout', {}); keluarkan(); location.hash = '#/login'; });
}

let urutan = 0;
async function tampil() {
  const ini = ++urutan, [jalur, cari = ''] = location.hash.replace(/^#\/?/, '').split('?'), p = Object.fromEntries(new URLSearchParams(cari)), wadah = $('#isi');
  let nama = Object.hasOwn(HAL, jalur) ? jalur : 'hilang', html;
  wadah.classList.add('sibuk');
  try {
    if (!S.saya && !HAL[nama].bebas) { location.replace('#/login'); return; }
    if (S.saya && HAL[nama].bebas) { location.replace('#/'); return; }
    if (S.saya) await segarkan();
    if (ini !== urutan) return;
    if (S.saya && !S.m && !HAL[nama].tanpaData) { if (admin()) nama = 'impor'; else html = h`<h1>Data belum dimuat</h1><p>Hubungi admin untuk memuat Excel.</p>`; }
    if (HAL[nama].admin && !admin()) html = h`<h1>Hanya admin yang bisa membuka halaman ini</h1>`;
    const pasang = !html;
    html ??= await HAL[nama].isi(p);
    if (ini !== urutan) return;
    gambarMenu(nama);
    wadah.innerHTML = h`${html}${S.m && h`<footer><span>Workshop: <b>MTC Workshop</b></span><span>Data sampai: <b>${tgl(S.m.transaksi[0]?.tanggal)}</b></span><span>Excel dimuat: <b>${tgl(S.impor.waktu)} ${S.impor.waktu.slice(11, 16)}</b></span></footer>`}`;
    document.title = `${HAL[nama].judul} - Gudang GPA`;
    tampilPesan(...(S.pesan ?? [''])); S.pesan = null;
    if (pasang) {
      HAL[nama].pasang?.();
      $$('.cari-barang').forEach(pasangCari);
      $$('form.saring:not([data-sandi])').forEach(f => f.addEventListener('submit', e => { e.preventDefault(); location.hash = ke(jalur, Object.fromEntries(new FormData(f))); }));
      $$('form[data-otomatis] select').forEach(s => s.addEventListener('change', () => s.form.requestSubmit()));
      $('[data-unduh]')?.addEventListener('click', () => {
        const [nm, judul, baris] = HAL[nama].unduh(), a = document.createElement('a');
        a.href = URL.createObjectURL(buatXlsx(nm, judul, baris)); a.download = `${nm} ${hariIni()}.xlsx`; a.click();
        setTimeout(() => URL.revokeObjectURL(a.href), 60000);
      });
      $('[autofocus]', wadah)?.focus();
    }
  } catch (e) {
    if (!(e instanceof Salah)) console.error(e);
    tampilPesan(e instanceof Salah ? e.message : 'Terjadi kesalahan. Muat ulang halaman.');
  } finally { if (ini === urutan) wadah.classList.remove('sibuk'); }
}
async function mulai() {
  try { S.saya = (await api('saya')).saya; } catch (e) { tampilPesan(e.message); return; }
  if (S.saya && /^#\/(login|admin)/.test(location.hash)) location.hash = '#/'; else await tampil();
}
addEventListener('hashchange', () => { scrollTo(0, 0); tampil(); });
mulai();
