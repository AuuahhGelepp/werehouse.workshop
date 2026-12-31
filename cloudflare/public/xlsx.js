// Pembaca dan penulis .xlsx kecil, tanpa pustaka luar. Berjalan di browser dan Node.
const dekode = new TextDecoder(), enkode = new TextEncoder();
const NAMA = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const buka = s => s.includes('&') ? s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (a, k) => k[0] !== '#' ? NAMA[k] ?? a : String.fromCodePoint(/^#x/i.test(k) ? parseInt(k.slice(2), 16) : +k.slice(1))) : s;
const atribut = (s, n) => { const m = s.match(new RegExp(`(?:^|\\s)${n}="([^"]*)"`)); return m ? buka(m[1]) : null; };
const isiTeks = s => { let t = ''; for (const m of s.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) t += m[1]; return buka(t); };

function daftarZip(buf) {
  const v = new DataView(buf);
  let e = buf.byteLength - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('bukan zip');
  const isi = new Map();
  let p = v.getUint32(e + 16, true);
  for (let n = v.getUint16(e + 10, true); n; n--) {
    if (v.getUint32(p, true) !== 0x02014b50) throw new Error('zip rusak');
    const nama = v.getUint16(p + 28, true), lokal = v.getUint32(p + 42, true);
    const mulai = lokal + 30 + v.getUint16(lokal + 26, true) + v.getUint16(lokal + 28, true);
    isi.set(dekode.decode(new Uint8Array(buf, p + 46, nama)), { cara: v.getUint16(p + 10, true), data: new Uint8Array(buf, mulai, v.getUint32(p + 20, true)) });
    p += 46 + nama + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return isi;
}

function alir(b) {
  const s = new Blob([b.data]).stream();
  return (b.cara === 8 ? s.pipeThrough(new DecompressionStream('deflate-raw')) : s).pipeThrough(new TextDecoderStream());
}
const semuaTeks = async b => { let s = ''; const r = alir(b).getReader(); for (let x; !(x = await r.read()).done;) s += x.value; return s; };

/** Tanggal Excel menjadi { tgl: 'YYYY-MM-DD HH:MM:SS' }. */
function keTanggal(n, awal1904) {
  if (n < 1) return { jam: n };
  const hari = awal1904 ? n + 1462 : n < 60 ? n + 1 : n;
  return { tgl: new Date(Math.round((hari - 25569) * 86400) * 1000).toISOString().slice(0, 19).replace('T', ' ') };
}

export async function bukaXlsx(buf) {
  const zip = daftarZip(buf), ambil = async n => zip.has(n) ? semuaTeks(zip.get(n)) : '';
  const buku = await ambil('xl/workbook.xml'), rel = new Map(), lembar = new Map();
  for (const [, a] of (await ambil('xl/_rels/workbook.xml.rels')).matchAll(/<Relationship\s([^>]*?)\/?>/g)) rel.set(atribut(a, 'Id'), atribut(a, 'Target'));
  for (const [, a] of buku.matchAll(/<sheet\s([^>]*?)\/?>/g)) {
    const t = rel.get(atribut(a, 'r:id')) ?? '';
    lembar.set(atribut(a, 'name'), t.startsWith('/') ? t.slice(1) : 'xl/' + t);
  }
  if (!lembar.size) throw new Error('tidak ada lembar');
  const awal1904 = /<workbookPr[^>]*date1904="(1|true)"/.test(buku);
  const teks = [...(await ambil('xl/sharedStrings.xml')).matchAll(/<si(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/si>)/g)].map(m => isiTeks(m[1] ?? ''));
  const gaya = await ambil('xl/styles.xml'), format = new Map();
  for (const [, a] of gaya.matchAll(/<numFmt\s([^>]*?)\/?>/g)) format.set(+atribut(a, 'numFmtId'), atribut(a, 'formatCode'));
  const waktu = id => format.has(id) ? /[dmhysDMHYS]/.test(format.get(id).split(';')[0].replace(/"[^"]*"|\\.|_.|\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '')) : (id >= 14 && id <= 22) || (id >= 45 && id <= 47);
  const tanggal = [...(gaya.match(/<cellXfs[\s\S]*?<\/cellXfs>/)?.[0] ?? '').matchAll(/<xf\s([^>]*?)\/?>/g)].map(m => waktu(+atribut(m[1], 'numFmtId')));

  function sel(a, isi) {
    if (isi === undefined) return null;
    const t = atribut(a, 't');
    if (t === 'inlineStr') return isiTeks(isi);
    const v = isi.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/)?.[1];
    if (v === undefined || v === '') return null;
    if (t === 's') return teks[+v] ?? null;
    if (t === 'str' || t === 'e') return buka(v);
    if (t === 'b') return v === '1';
    if (t === 'd') return { tgl: v.replace('T', ' ').slice(0, 19).padEnd(19, ' 00:00:00'.slice(-Math.max(0, 19 - v.length))) };
    return tanggal[+(atribut(a, 's') ?? 0)] ? keTanggal(+v, awal1904) : +v;
  }
  const kolom = r => { let n = 0; for (const c of r) { const k = c.charCodeAt(0) - 64; if (k < 1 || k > 26) break; n = n * 26 + k; } return n - 1; };

  return {
    lembar: [...lembar.keys()],
    /** Menghasilkan [nomor baris, isi]. Dibaca mengalir karena lembar TRANSAKSI bisa puluhan MB. */
    async *baris(nama) {
      const b = zip.get(lembar.get(nama));
      if (!b) throw new Error('lembar hilang');
      const r = alir(b).getReader();
      let sisa = '', nomor = 0;
      for (let x; !(x = await r.read()).done;) {
        const potong = (sisa + x.value).split('</row>');
        sisa = potong.pop();
        for (const p of potong) {
          const m = p.lastIndexOf('<row'), akhir = p.indexOf('>', m), hasil = [];
          if (m < 0) continue;
          nomor = +(atribut(p.slice(m + 4, akhir), 'r') ?? nomor + 1);
          let i = 0;
          for (const [, a, , isi] of p.slice(akhir + 1).matchAll(/<c((?:\s[^>]*?)?)(\/>|>([\s\S]*?)<\/c>)/g)) {
            const k = atribut(a, 'r');
            if (k) i = kolom(k);
            hasil[i++] = sel(a, isi);
          }
          yield [nomor, hasil];
        }
      }
    },
  };
}

// ---------- Menulis ----------
const CRC = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n; });
const crc = d => { let c = ~0; for (const b of d) c = CRC[(c ^ b) & 255] ^ (c >>> 8); return ~c >>> 0; };

function zip(berkas) {
  const bagian = [], pusat = [];
  let geser = 0, besarPusat = 0;
  for (const [nama, isi] of berkas) {
    const n = enkode.encode(nama), d = enkode.encode(isi), h = new DataView(new ArrayBuffer(30)), p = new DataView(new ArrayBuffer(46)), c = crc(d);
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 33, true);
    h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);
    p.setUint32(0, 0x02014b50, true); p.setUint16(4, 20, true); p.setUint16(6, 20, true); p.setUint16(8, 0x800, true); p.setUint16(14, 33, true);
    p.setUint32(16, c, true); p.setUint32(20, d.length, true); p.setUint32(24, d.length, true); p.setUint16(28, n.length, true); p.setUint32(42, geser, true);
    bagian.push(h.buffer, n, d); pusat.push(p.buffer, n);
    geser += 30 + n.length + d.length; besarPusat += 46 + n.length;
  }
  const e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, berkas.length, true); e.setUint16(10, berkas.length, true); e.setUint32(12, besarPusat, true); e.setUint32(16, geser, true);
  return new Blob([...bagian, ...pusat, e.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const xml = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
/** Teks selalu ditulis sebagai teks, jadi isi yang diawali "=" tidak menjadi rumus. */
export function buatXlsx(nama, judul, baris) {
  const K = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', S = 'http://schemas.openxmlformats.org/', P = S + 'package/2006/', M = S + 'spreadsheetml/2006/main', R = S + 'officeDocument/2006/relationships';
  const isi = [judul, ...baris].map(r => '<row>' + r.map(v => v === null || v === undefined || v === '' ? '<c/>' : typeof v === 'number' ? `<c><v>${v}</v></c>` : `<c t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`).join('') + '</row>').join('');
  return zip([
    ['[Content_Types].xml', `${K}<Types xmlns="${P}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`],
    ['_rels/.rels', `${K}<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${K}<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="${xml(nama.slice(0, 31))}" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', `${K}<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
    ['xl/worksheets/sheet1.xml', `${K}<worksheet xmlns="${M}"><sheetData>${isi}</sheetData></worksheet>`],
  ]);
}
