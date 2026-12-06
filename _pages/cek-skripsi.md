---
permalink: /cek-skripsi/
title: "Cek Proposal & Skripsi"
excerpt: "Koreksi singkat format proposal, skripsi, dan presentasi berdasarkan Panduan Tugas Akhir ITK."
author_profile: true
---

Unggah naskah **proposal/laporan TA (.docx)** atau **slide presentasi (.pptx)** untuk mendapatkan koreksi singkat sebelum diserahkan ke pembimbing. Pemeriksaan mengacu pada [Panduan Tugas Akhir ITK](https://me.itk.ac.id/asset/backend/upload/ckeditor/files/Panduan%20Tugas%20Akhir(1).pdf) (Pusat Penjaminan Mutu, 2020).

<style>
.cks{--bd:#e2e8f0;--bg:#fff;--mut:#64748b;--acc:#2563eb;--soft:#f8fafc;--ok:#16a34a;--warn:#d97706;--bad:#dc2626}
html[data-theme="dark"] .cks{--bd:#334155;--bg:#0f172a;--mut:#94a3b8;--acc:#60a5fa;--soft:#1e293b}
.cks-modes{display:flex;flex-wrap:wrap;gap:.5rem;margin:.75rem 0}
.cks-modes label{display:flex;gap:.45rem;align-items:center;border:1px solid var(--bd);border-radius:.6rem;padding:.5rem .85rem;cursor:pointer;background:var(--bg)}
.cks-modes input:checked+span{font-weight:700;color:var(--acc)}
.cks-drop{display:block;border:2px dashed var(--bd);border-radius:.9rem;padding:2rem 1rem;text-align:center;cursor:pointer;background:var(--soft);transition:.15s}
.cks-drop.is-over,.cks-drop:hover{border-color:var(--acc)}
.cks-drop b{color:var(--acc)}
.cks-drop small{display:block;color:var(--mut);margin-top:.35rem}
.cks-drop input[type="file"]{display:none!important}
.cks-out{margin-top:1.5rem}
.cks-sum{display:flex;gap:1rem;align-items:center;border:1px solid var(--bd);border-radius:.9rem;padding:1rem;background:var(--bg)}
.cks-score{--p:0;width:72px;height:72px;border-radius:50%;flex:none;display:grid;place-items:center;background:conic-gradient(var(--acc) calc(var(--p)*1%),var(--bd) 0)}
.cks-score span{width:56px;height:56px;border-radius:50%;background:var(--bg);display:grid;place-items:center;font-weight:800;font-size:1.2rem}
.cks-ttl{font-weight:700;font-size:1.05rem}.cks-file{color:var(--mut);font-size:.85rem;word-break:break-all}.cks-cnt{font-size:.88rem;margin-top:.2rem}
.cks-g{border:1px solid var(--bd);border-radius:.75rem;margin-top:.75rem;background:var(--bg)}
.cks-g summary{cursor:pointer;padding:.7rem 1rem;font-weight:700}
.cks-g ul{list-style:none;margin:0;padding:0 1rem .8rem}
.cks-g li{display:flex;gap:.6rem;padding:.45rem 0;border-top:1px solid var(--bd);font-size:.92rem}
.cks-g li small{display:block;color:var(--mut);font-size:.8rem;margin-top:.1rem}
.cks-ol{margin:0;padding:0 1rem .8rem 2.4rem;font-size:.88rem}
.cks-act{display:flex;gap:.5rem;margin-top:1rem}
.cks-act button{padding:.5rem .9rem;border-radius:.5rem;border:1px solid var(--acc);background:var(--acc);color:#fff;font-weight:600;cursor:pointer}
.cks-act button+button{background:transparent;color:var(--acc)}
.cks-note{font-size:.8rem;color:var(--mut);margin-top:.8rem}
.cks-err{color:var(--bad);font-weight:600}.cks-load{color:var(--mut)}
</style>

<div class="cks" data-cks>
<div class="cks-modes" role="radiogroup" aria-label="Jenis dokumen">
<label><input type="radio" name="cks-mode" value="proposal" checked><span>Proposal TA / seminar proposal</span></label>
<label><input type="radio" name="cks-mode" value="laporan"><span>Laporan TA (skripsi) / sidang</span></label>
</div>
<label class="cks-drop" data-cks-drop>
<input type="file" accept=".docx,.pptx" hidden data-cks-file>
<b>Pilih file</b> atau seret ke sini
<small>Naskah <code>.docx</code> atau presentasi <code>.pptx</code> · file diperiksa di browser Anda dan tidak diunggah ke mana pun</small>
</label>
<div class="cks-out" data-cks-out aria-live="polite"></div>
</div>

<script src="https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js" defer></script>
<script src="{{ '/assets/js/cek-skripsi.js' | relative_url }}" defer></script>

### Apa yang diperiksa

**Naskah (.docx)**

- **Tata letak** — kertas A4; margin dalam 4 cm, atas/luar/bawah 3 cm; header "Tugas Akhir Program Studi …"; nomor halaman romawi kecil di bagian awal.
- **Teks isi** — Times New Roman 12 pt, spasi 1,5, rata kiri-kanan, indentasi baris pertama 1 cm.
- **Sistematika** — bagian awal (pengesahan, kata pengantar, abstrak, daftar isi/gambar/tabel); BAB I–III untuk proposal, BAB I–V untuk laporan; subbab wajib di Bab I dan Bab III.
- **Judul** — bab kapital, tebal, 16 pt, rata tengah; subbab tebal 14 pt; penomoran maksimal 3 tingkat.
- **Abstrak** — 200–350 kata, satu paragraf, spasi 1, maksimal 5 kata kunci (laporan: Indonesia + Inggris).
- **Gambar & tabel** — keterangan gambar di bawah, judul tabel di atas, nomor mengikuti bab, semuanya dirujuk di teks.
- **Pustaka** — gaya Harvard (Nama, Tahun), memakai reference manager, ±70% terbitan 10 tahun terakhir, urut alfabetis, hanging indent 1,27 cm.
- **Bahasa** — kalimat pasif tanpa saya/kami/kita/penulis, istilah asing dicetak miring, kesalahan EYD yang umum.

**Presentasi (.pptx)** — kelengkapan isi (latar belakang hingga jadwal dan daftar pustaka), jumlah slide, kepadatan teks, ukuran huruf, penggunaan visual, dan sitasi.

Pemeriksaan otomatis ini hanya menilai **format dan kelengkapan**. Substansi, kebaruan, dan ketepatan metode tetap ditinjau bersama dosen pembimbing. Ketentuan prodi/fakultas yang lebih spesifik tetap berlaku.
{: .notice--info}
