/*
 * Cek Skripsi ITK — koreksi singkat format proposal/laporan TA (.docx)
 * dan presentasi (.pptx) berdasarkan Panduan Tugas Akhir ITK (PPM, 2020).
 * Semua pemrosesan dilakukan di browser; file tidak dikirim ke server.
 * Butuh JSZip (dimuat oleh shortcode cek-skripsi).
 */
(function () {
  'use strict';

  var W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  var A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  var TW_CM = 566.93; // twip per cm
  var THIS_YEAR = new Date().getFullYear();

  // ───────────────────────── helpers ─────────────────────────
  function parseXml(s) { return new DOMParser().parseFromString(s, 'application/xml'); }
  function kids(el, name) { var o = []; if (!el) return o; for (var c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) o.push(c); return o; }
  function kid(el, name) { return kids(el, name)[0] || null; }
  function wa(el, name) { return el ? (el.getAttributeNS(W, name) || el.getAttribute('w:' + name)) : null; }
  function cm(tw) { return (tw / TW_CM).toFixed(2).replace(/\.?0+$/, '') + ' cm'; }
  function near(a, b, tol) { return Math.abs(a - b) <= tol; }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function words(s) { return (s.match(/[A-Za-zÀ-ÿ0-9][A-Za-zÀ-ÿ0-9'’\-]*/g) || []).length; }
  function norm(s) { return s.replace(/\s+/g, ' ').trim(); }
  function topKey(map) { var best = null, bv = -1; for (var k in map) if (map[k] > bv) { bv = map[k]; best = k; } return best; }
  function share(map, key) { var t = 0; for (var k in map) t += map[k]; return t ? map[key] / t : 0; }

  // ───────────────────────── report model ─────────────────────────
  function Report(title) { this.title = title; this.groups = []; }
  Report.prototype.group = function (name) { var g = { name: name, items: [] }; this.groups.push(g); return g; };
  function add(g, status, label, detail) { g.items.push({ s: status, l: label, d: detail || '' }); }
  var OK = 'ok', WARN = 'warn', BAD = 'bad', INFO = 'info';

  // ───────────────────────── DOCX ─────────────────────────
  function buildStyles(stylesXml) {
    var doc = parseXml(stylesXml), map = {}, defaults = { font: null, sz: null, line: null, rule: null, jc: null, first: null };
    var dd = doc.getElementsByTagNameNS(W, 'docDefaults')[0];
    if (dd) {
      var rpr = dd.getElementsByTagNameNS(W, 'rPr')[0], ppr = dd.getElementsByTagNameNS(W, 'pPr')[0];
      readRPr(rpr, defaults); readPPr(ppr, defaults);
    }
    var list = doc.getElementsByTagNameNS(W, 'style');
    for (var i = 0; i < list.length; i++) {
      var s = list[i], id = wa(s, 'styleId'), o = { basedOn: wa(kid(s, 'basedOn'), 'val'), name: wa(kid(s, 'name'), 'val') || id, type: wa(s, 'type') };
      readRPr(kid(s, 'rPr'), o); readPPr(kid(s, 'pPr'), o);
      o.outline = wa(kid(kid(s, 'pPr'), 'outlineLvl'), 'val');
      map[id] = o;
      if (wa(s, 'default') === '1' && o.type === 'paragraph') map.__default = id;
    }
    function resolve(id, key, depth) {
      depth = depth || 0; var s = map[id];
      if (!s || depth > 20) return null;
      if (s[key] != null) return s[key];
      return s.basedOn ? resolve(s.basedOn, key, depth + 1) : null;
    }
    return { map: map, defaults: defaults, get: function (id, key) { var v = id ? resolve(id, key) : null; if (v == null && map.__default) v = resolve(map.__default, key); return v != null ? v : defaults[key]; } };
  }
  function readRPr(rpr, o) {
    if (!rpr) return;
    var f = kid(rpr, 'rFonts'); if (f) o.font = wa(f, 'ascii') || wa(f, 'hAnsi') || (wa(f, 'asciiTheme') ? '(theme)' : o.font);
    var sz = kid(rpr, 'sz'); if (sz) o.sz = +wa(sz, 'val');
    var b = kid(rpr, 'b'); if (b) o.bold = wa(b, 'val') !== '0' && wa(b, 'val') !== 'false';
    var it = kid(rpr, 'i'); if (it) o.italic = wa(it, 'val') !== '0' && wa(it, 'val') !== 'false';
    var cap = kid(rpr, 'caps'); if (cap) o.caps = wa(cap, 'val') !== '0';
  }
  function readPPr(ppr, o) {
    if (!ppr) return;
    var sp = kid(ppr, 'spacing'); if (sp && wa(sp, 'line')) { o.line = +wa(sp, 'line'); o.rule = wa(sp, 'lineRule') || 'auto'; }
    var jc = kid(ppr, 'jc'); if (jc) o.jc = wa(jc, 'val');
    var ind = kid(ppr, 'ind'); if (ind) { if (wa(ind, 'firstLine') != null) o.first = +wa(ind, 'firstLine'); if (wa(ind, 'hanging') != null) o.hanging = +wa(ind, 'hanging'); }
  }

  function readParagraphs(docXml, st) {
    var doc = parseXml(docXml), body = doc.getElementsByTagNameNS(W, 'body')[0], out = [], tables = [];
    function walk(container, inTable) {
      for (var el = container.firstElementChild; el; el = el.nextElementSibling) {
        if (el.localName === 'p') out.push(para(el, inTable));
        else if (el.localName === 'tbl') {
          tables.push({ index: out.length });
          out.push({ table: true, text: '', idx: out.length });
          var cells = el.getElementsByTagNameNS(W, 'p');
          for (var i = 0; i < cells.length; i++) { var p = para(cells[i], true); p.inTable = true; out.push(p); }
        } else if (el.localName === 'sdt') { var c = kid(el, 'sdtContent'); if (c) walk(c, inTable); }
      }
    }
    function para(p, inTable) {
      var ppr = kid(p, 'pPr'), sid = wa(kid(ppr, 'pStyle'), 'val'), o = {};
      readPPr(ppr, o);
      var text = '', runs = [], hasDrawing = p.getElementsByTagNameNS(W, 'drawing').length > 0 || p.getElementsByTagName('v:imagedata').length > 0 || p.getElementsByTagNameNS(W, 'pict').length > 0;
      var rs = p.getElementsByTagNameNS(W, 'r');
      for (var i = 0; i < rs.length; i++) {
        var r = rs[i], t = '';
        for (var c = r.firstElementChild; c; c = c.nextElementSibling) {
          if (c.localName === 't') t += c.textContent; else if (c.localName === 'tab') t += '\t'; else if (c.localName === 'br') t += ' ';
        }
        if (!t) continue;
        var ro = {}; readRPr(kid(r, 'rPr'), ro);
        var rsid = wa(kid(kid(r, 'rPr'), 'rStyle'), 'val');
        runs.push({
          t: t,
          font: ro.font || (rsid && st.get(rsid, 'font')) || st.get(sid, 'font'),
          sz: ro.sz || (rsid && st.get(rsid, 'sz')) || st.get(sid, 'sz') || 22,
          bold: ro.bold != null ? ro.bold : !!st.get(sid, 'bold'),
          italic: ro.italic != null ? ro.italic : !!st.get(sid, 'italic')
        });
        text += t;
      }
      var styleName = sid && st.map[sid] ? (st.map[sid].name || sid) : '';
      var outline = sid ? (function f(id, d) { var s = st.map[id]; if (!s || d > 20) return null; if (s.outline != null) return s.outline; return s.basedOn ? f(s.basedOn, d + 1) : null; })(sid, 0) : null;
      return {
        text: norm(text), raw: text, runs: runs, style: sid, styleName: styleName, outline: outline,
        line: o.line != null ? o.line : st.get(sid, 'line'), rule: o.rule || st.get(sid, 'rule') || 'auto',
        jc: o.jc || st.get(sid, 'jc'), first: o.first != null ? o.first : st.get(sid, 'first'), hanging: o.hanging != null ? o.hanging : st.get(sid, 'hanging'),
        drawing: hasDrawing, inTable: !!inTable, sect: !!(ppr && kid(ppr, 'sectPr')), sectPr: ppr && kid(ppr, 'sectPr')
      };
    }
    walk(body, false);
    var sects = [].slice.call(doc.getElementsByTagNameNS(W, 'sectPr'));
    return { paras: out, sects: sects, tables: tables };
  }

  function domFont(p) { var m = {}; p.runs.forEach(function (r) { var k = r.font || '?'; m[k] = (m[k] || 0) + r.t.length; }); return topKey(m); }
  function domSize(p) { var m = {}; p.runs.forEach(function (r) { m[r.sz] = (m[r.sz] || 0) + r.t.length; }); return +topKey(m); }
  function allBold(p) { var b = 0, t = 0; p.runs.forEach(function (r) { if (/\S/.test(r.t)) { t += r.t.length; if (r.bold) b += r.t.length; } }); return t && b / t > 0.8; }

  var RX_BAB = /^BAB\s+([IVX]+)\b\.?\s*(.*)$/i;
  var FRONT = [
    { k: 'Lembar Pengesahan', rx: /^(LEMBAR|HALAMAN)\s+PENGESAHAN/i, prop: true, lap: true },
    { k: 'Pernyataan Keaslian', rx: /PERNYATAAN\s+(KEASLIAN|ORISINALITAS)/i, prop: false, lap: true },
    { k: 'Kata Pengantar', rx: /^KATA\s+PENGANTAR$/i, prop: true, lap: true },
    { k: 'Abstrak (Indonesia)', rx: /^ABSTRAK$/i, prop: true, lap: true },
    { k: 'Abstract (Inggris)', rx: /^ABSTRACT$/i, prop: false, lap: true },
    { k: 'Daftar Isi', rx: /^DAFTAR\s+ISI$/i, prop: true, lap: true },
    { k: 'Daftar Gambar', rx: /^DAFTAR\s+GAMBAR$/i, prop: true, lap: true },
    { k: 'Daftar Tabel', rx: /^DAFTAR\s+TABEL$/i, prop: true, lap: true },
    { k: 'Daftar Pustaka', rx: /^DAFTAR\s+PUSTAKA$/i, prop: true, lap: true }
  ];
  var CHAPTERS = {
    proposal: [
      { n: 'I', t: /PENDAHULUAN/i, name: 'Pendahuluan' },
      { n: 'II', t: /TINJAUAN\s+PUSTAKA|KAJIAN\s+PUSTAKA|LANDASAN\s+TEORI/i, name: 'Tinjauan Pustaka' },
      { n: 'III', t: /METOD/i, name: 'Metode Penelitian' }
    ],
    laporan: [
      { n: 'I', t: /PENDAHULUAN/i, name: 'Pendahuluan' },
      { n: 'II', t: /TINJAUAN\s+PUSTAKA|KAJIAN\s+PUSTAKA|LANDASAN\s+TEORI/i, name: 'Tinjauan Pustaka' },
      { n: 'III', t: /METOD/i, name: 'Metode Penelitian' },
      { n: 'IV', t: /HASIL/i, name: 'Hasil dan Pembahasan' },
      { n: 'V', t: /PENUTUP|KESIMPULAN/i, name: 'Penutup' }
    ]
  };
  var BAB1_SUBS = [
    ['Latar Belakang', /latar\s+belakang/i], ['Rumusan Masalah', /rumusan\s+masalah|perumusan\s+masalah/i],
    ['Tujuan', /^(\d+(\.\d+)*\.?\s*)?tujuan/i], ['Batasan / Ruang Lingkup', /batasan|ruang\s+lingkup/i],
    ['Manfaat', /manfaat/i], ['Kerangka Penelitian', /kerangka/i]
  ];
  var BAB3_SUBS = [['Prosedur / Tahapan', /prosedur|tahap(an)?/i], ['Diagram Alir', /diagram\s+alir|flowchart|bagan\s+alir/i], ['Variabel', /variabel/i], ['Jadwal Penelitian', /jadwal/i]];

  function checkDocx(zip, mode) {
    return Promise.all([
      zip.file('word/document.xml').async('string'),
      zip.file('word/styles.xml') ? zip.file('word/styles.xml').async('string') : Promise.resolve('<w:styles xmlns:w="' + W + '"/>'),
      zip.file('word/settings.xml') ? zip.file('word/settings.xml').async('string') : Promise.resolve(''),
      Promise.all(zip.file(/^word\/header\d*\.xml$/).map(function (f) { return f.async('string'); })),
      Promise.all(zip.file(/^word\/footer\d*\.xml$/).map(function (f) { return f.async('string'); }))
    ]).then(function (r) {
      var st = buildStyles(r[1]), parsed = readParagraphs(r[0], st), P = parsed.paras;
      var rep = new Report(mode === 'laporan' ? 'Laporan Tugas Akhir / Skripsi' : 'Proposal Tugas Akhir');

      // ── locate structure ──
      var babIdx = [], frontFound = {}, dpIdx = -1, lampIdx = -1, absIdx = -1, absEnIdx = -1;
      P.forEach(function (p, i) {
        if (p.table || p.inTable || !p.text) return;
        var m = p.text.match(RX_BAB);
        if (m && p.text.length < 120) {
          var title = m[2];
          if (!title) { for (var j = i + 1; j < Math.min(i + 4, P.length); j++) if (P[j].text) { title = P[j].text; break; } }
          babIdx.push({ i: i, n: m[1].toUpperCase(), title: title, p: p });
        }
        FRONT.forEach(function (f) { if (f.rx.test(p.text) && p.text.length < 60 && frontFound[f.k] == null) frontFound[f.k] = i; });
        if (/^DAFTAR\s+PUSTAKA$/i.test(p.text)) dpIdx = i;
        if (/^LAMPIRAN\b/i.test(p.text) && p.text.length < 40) lampIdx = i;
        if (/^ABSTRAK$/i.test(p.text) && absIdx < 0) absIdx = i;
        if (/^ABSTRACT$/i.test(p.text) && absEnIdx < 0) absEnIdx = i;
      });
      // skip entries from Daftar Isi (TOC lines typically contain page numbers / dots)
      var seen = {}; babIdx = babIdx.filter(function (b) { if (/\.{3,}|\t\s*\d+$/.test(b.p.raw) || /^TOC|^toc/i.test(b.p.style || '')) return false; if (seen[b.n]) return false; seen[b.n] = 1; return true; });
      if (dpIdx >= 0) { for (var k = P.length - 1; k >= 0; k--) if (/^DAFTAR\s+PUSTAKA$/i.test(P[k].text)) { dpIdx = k; break; } }
      var bodyStart = babIdx.length ? babIdx[0].i : 0, bodyEnd = dpIdx > bodyStart ? dpIdx : P.length;

      // ── 1. Tata letak halaman ──
      var g1 = rep.group('Tata letak halaman');
      var sect = parsed.sects[parsed.sects.length - 1];
      if (sect) {
        var pg = kid(sect, 'pgSz'), w = +wa(pg, 'w'), h = +wa(pg, 'h');
        if (near(Math.min(w, h), 11906, 60) && near(Math.max(w, h), 16838, 60)) add(g1, OK, 'Ukuran kertas A4');
        else add(g1, BAD, 'Ukuran kertas bukan A4', 'Terdeteksi ' + cm(w) + ' × ' + cm(h) + '. Pedoman: A4 (21 × 29,7 cm).');
        var mg = kid(sect, 'pgMar'), mirror = /mirrorMargins/.test(r[2]);
        var top = +wa(mg, 'top'), bot = +wa(mg, 'bottom'), left = +wa(mg, 'left'), right = +wa(mg, 'right'), gut = +(wa(mg, 'gutter') || 0);
        var inside = (mirror ? left : left) + gut, outside = right, tol = 45;
        var ok = near(inside, 4 * TW_CM, tol) && near(top, 3 * TW_CM, tol) && near(bot, 3 * TW_CM, tol) && near(outside, 3 * TW_CM, tol);
        add(g1, ok ? OK : BAD, 'Margin ' + (ok ? 'sesuai' : 'belum sesuai'),
          'Terdeteksi: ' + (mirror ? 'dalam ' : 'kiri ') + cm(inside) + ', atas ' + cm(top) + ', ' + (mirror ? 'luar ' : 'kanan ') + cm(outside) + ', bawah ' + cm(bot) +
          (gut ? ' (termasuk gutter ' + cm(gut) + ')' : '') + '. Pedoman: dalam/kiri 4 cm; atas, luar/kanan, bawah 3 cm.');
        if (mirror) add(g1, INFO, 'Mirror margins aktif (cetak bolak-balik)');
      } else add(g1, WARN, 'Pengaturan halaman tidak terbaca');

      var hdrText = r[3].map(function (x) { return parseXml(x).documentElement.textContent; }).join(' ');
      if (/Tugas\s+Akhir\s+Program\s+Studi/i.test(hdrText)) add(g1, OK, 'Header "Tugas Akhir Program Studi …" ada');
      else add(g1, WARN, 'Header "Tugas Akhir Program Studi …" tidak ditemukan', 'Pedoman: header berisi "Tugas Akhir Program Studi ……", footer hanya nomor halaman.');
      var ftrHasPage = r[4].some(function (x) { return /PAGE/.test(x); });
      add(g1, ftrHasPage ? OK : WARN, ftrHasPage ? 'Nomor halaman ada di footer' : 'Field nomor halaman di footer tidak terdeteksi');
      var fmts = parsed.sects.map(function (s) { return wa(kid(s, 'pgNumType'), 'fmt'); });
      if (fmts.indexOf('lowerRoman') > -1) add(g1, OK, 'Bagian awal memakai nomor romawi kecil (i, ii, iii)');
      else add(g1, WARN, 'Nomor romawi kecil untuk bagian awal tidak terdeteksi', 'Pedoman: halaman awal (pengesahan s.d. daftar notasi) bernomor i, ii, iii; isi (Bab I dst.) bernomor 1, 2, 3. Buat section break terpisah.');

      // ── 2. Format teks isi ──
      var g2 = rep.group('Format teks isi');
      var fontM = {}, sizeM = {}, lineM = {}, jcM = {}, firstM = {}, nBody = 0;
      for (var i = bodyStart; i < bodyEnd; i++) {
        var p = P[i];
        if (p.table || p.inTable || p.drawing || p.text.length < 120 || RX_BAB.test(p.text) || /^(Gambar|Tabel)\s+\d/i.test(p.text) || p.outline != null || /heading|judul|caption|toc|list/i.test(p.styleName)) continue;
        nBody++; var L = p.text.length;
        var f = domFont(p); fontM[f] = (fontM[f] || 0) + L;
        var s = domSize(p); sizeM[s] = (sizeM[s] || 0) + L;
        var ls = p.rule === 'auto' && p.line ? (p.line / 240).toFixed(2) : (p.line ? p.line / 20 + 'pt ' + p.rule : '1.00');
        lineM[ls] = (lineM[ls] || 0) + L;
        var j = p.jc || 'left'; jcM[j] = (jcM[j] || 0) + L;
        var fi = p.first ? Math.round(p.first / TW_CM * 10) / 10 : 0; firstM[fi] = (firstM[fi] || 0) + L;
      }
      if (nBody < 3) add(g2, WARN, 'Paragraf isi terlalu sedikit untuk dianalisis', 'Pastikan judul bab ditulis "BAB I PENDAHULUAN" dst.');
      else {
        var tf = topKey(fontM), ts = +topKey(sizeM), tl = topKey(lineM), tj = topKey(jcM), tfi = +topKey(firstM);
        add(g2, /times new roman/i.test(tf) ? OK : BAD, 'Jenis huruf: ' + tf, 'Pedoman: Times New Roman. (' + Math.round(share(fontM, tf) * 100) + '% teks isi)');
        add(g2, ts === 24 ? OK : BAD, 'Ukuran huruf: ' + ts / 2 + ' pt', 'Pedoman: 12 pt.');
        add(g2, tl === '1.50' ? OK : BAD, 'Spasi baris: ' + tl, 'Pedoman: 1,5 spasi untuk isi (abstrak 1 spasi).');
        add(g2, tj === 'both' || tj === 'distribute' ? OK : BAD, 'Perataan: ' + ({ both: 'rata kiri-kanan', left: 'rata kiri', start: 'rata kiri', center: 'tengah' }[tj] || tj), 'Pedoman: justify (rata kiri-kanan).');
        add(g2, near(tfi, 1, 0.15) ? OK : WARN, 'Indentasi baris pertama: ' + tfi + ' cm', 'Pedoman: 1 cm.');
      }

      // ── 3. Struktur & sistematika ──
      var g3 = rep.group('Sistematika ' + (mode === 'laporan' ? 'laporan' : 'proposal'));
      FRONT.forEach(function (f) {
        var need = mode === 'laporan' ? f.lap : f.prop;
        if (!need) return;
        add(g3, frontFound[f.k] != null ? OK : (f.k === 'Daftar Gambar' || f.k === 'Daftar Tabel' ? WARN : BAD), f.k + (frontFound[f.k] != null ? ' ada' : ' tidak ditemukan'));
      });
      CHAPTERS[mode].forEach(function (c) {
        var b = babIdx.filter(function (x) { return x.n === c.n; })[0];
        if (!b) add(g3, BAD, 'BAB ' + c.n + ' ' + c.name.toUpperCase() + ' tidak ditemukan');
        else if (!c.t.test(b.title || '')) add(g3, WARN, 'BAB ' + c.n + ' berjudul "' + (b.title || '-') + '"', 'Pedoman: BAB ' + c.n + ' ' + c.name.toUpperCase() + '.');
        else add(g3, OK, 'BAB ' + c.n + ' ' + c.name);
      });
      var extra = babIdx.filter(function (b) { return !CHAPTERS[mode].some(function (c) { return c.n === b.n; }); });
      if (extra.length) add(g3, mode === 'proposal' ? WARN : INFO, 'Bab tambahan: ' + extra.map(function (b) { return 'BAB ' + b.n; }).join(', '), mode === 'proposal' ? 'Proposal menurut pedoman hanya Bab I–III.' : '');
      function subsIn(n, list) {
        var b = babIdx.filter(function (x) { return x.n === n; })[0]; if (!b) return;
        var nx = babIdx.filter(function (x) { return x.i > b.i; })[0], end = nx ? nx.i : bodyEnd;
        var heads = P.slice(b.i + 1, end).filter(function (p) { return p.text && p.text.length < 90 && !p.inTable && (p.outline != null || /heading/i.test(p.styleName) || /^\d+\.\d+/.test(p.text) || allBold(p)); }).map(function (p) { return p.text; });
        var miss = list.filter(function (s) { return !heads.some(function (h) { return s[1].test(h); }); }).map(function (s) { return s[0]; });
        add(g3, miss.length ? WARN : OK, 'Subbab BAB ' + n + (miss.length ? ' — belum ada: ' + miss.join(', ') : ' lengkap'));
      }
      subsIn('I', BAB1_SUBS); subsIn('III', BAB3_SUBS);
      if (mode === 'laporan') {
        var b2 = babIdx.filter(function (x) { return x.n === 'II'; })[0], b3 = babIdx.filter(function (x) { return x.n === 'III'; })[0];
        if (b2 && b3) { var hasPrev = P.slice(b2.i, b3.i).some(function (p) { return /penelitian\s+(terdahulu|sebelumnya)|state\s+of\s+the\s+art/i.test(p.text) && p.text.length < 90; }); add(g3, hasPrev ? OK : WARN, hasPrev ? 'Bab II memuat penelitian terdahulu' : 'Subbab "Penelitian Terdahulu" di Bab II tidak ditemukan', 'Pedoman: tinjauan pustaka wajib memuat penelitian terdahulu.'); }
      }

      // ── 4. Judul bab & subbab ──
      var g4 = rep.group('Format judul bab & subbab');
      if (babIdx.length) {
        var bad = babIdx.filter(function (b) { var p = b.p; return !(allBold(p) && domSize(p) === 32 && p.jc === 'center' && p.text === p.text.toUpperCase()); });
        add(g4, bad.length ? WARN : OK, bad.length ? 'Judul bab belum seragam: ' + bad.map(function (b) { return 'BAB ' + b.n; }).join(', ') : 'Judul bab: kapital, tebal, 16 pt, rata tengah',
          bad.length ? 'Pedoman: "BAB I" dst. huruf kapital, tebal, 16 pt, rata tengah, setiap bab di halaman baru. Contoh terdeteksi: ' + (function (p) { return domSize(p) / 2 + ' pt, ' + (allBold(p) ? 'tebal' : 'tidak tebal') + ', ' + (p.jc || 'left'); })(bad[0].p) : '');
      }
      var subs = P.slice(bodyStart, bodyEnd).filter(function (p) { return /^\d+\.\d+(\.\d+)?\.?\s+\S/.test(p.text) && p.text.length < 100 && !p.inTable; });
      if (subs.length) {
        var badSub = subs.filter(function (p) { return !(allBold(p) && domSize(p) === 28); });
        add(g4, badSub.length ? WARN : OK, 'Subbab bernomor: ' + subs.length + ' ditemukan' + (badSub.length ? ', ' + badSub.length + ' belum tebal 14 pt' : ''),
          badSub.length ? 'Pedoman: subbab & anak subbab tebal, 14 pt, rata kiri. Contoh: "' + badSub[0].text.slice(0, 60) + '" (' + domSize(badSub[0]) / 2 + ' pt)' : '');
        var deep = subs.filter(function (p) { return /^\d+\.\d+\.\d+\.\d+/.test(p.text); });
        if (deep.length) add(g4, WARN, deep.length + ' judul memakai penomoran 4 tingkat', 'Pedoman: penomoran umumnya sampai 3 tingkat (mis. 2.1.1).');
      } else add(g4, WARN, 'Subbab bernomor (1.1, 1.2 …) tidak terdeteksi');

      // ── 5. Abstrak ──
      var g5 = rep.group('Abstrak');
      function checkAbs(idx, label, kwRx) {
        if (idx < 0) { add(g5, mode === 'laporan' || label === 'Abstrak' ? BAD : INFO, label + ' tidak ditemukan'); return; }
        var txt = [], kw = null, lines = [];
        for (var i = idx + 1; i < Math.min(idx + 40, P.length); i++) {
          var p = P[i]; if (!p.text) continue;
          if (kwRx.test(p.text)) { kw = p.text; break; }
          if (FRONT.some(function (f) { return f.rx.test(p.text); }) || RX_BAB.test(p.text)) break;
          if (p.text.length > 150) { txt.push(p.text); lines.push(p.rule === 'auto' && p.line ? p.line / 240 : 1); }
        }
        var body = txt.length ? txt[txt.length - 1 >= 0 ? txt.length - 1 : 0] : '';
        // ambil paragraf terpanjang sebagai isi abstrak
        txt.forEach(function (t) { if (t.length > body.length) body = t; });
        var n = words(body);
        if (!n) { add(g5, WARN, label + ': isi tidak terbaca'); return; }
        add(g5, n >= 200 && n <= 350 ? OK : WARN, label + ': ' + n + ' kata', 'Panduan: 200–350 (pedoman menulis "karakter" di §2.3.3 namun "kata" di templat; umumnya dimaknai kata).');
        if (txt.length > 1) add(g5, WARN, label + ' terdiri dari ' + txt.length + ' paragraf', 'Pedoman: abstrak satu paragraf.');
        var avgLine = lines.reduce(function (a, b) { return a + b; }, 0) / (lines.length || 1);
        add(g5, avgLine <= 1.1 ? OK : WARN, label + ': spasi ' + avgLine.toFixed(1), 'Pedoman: abstrak 1 spasi.');
        if (kw) {
          var list = kw.replace(kwRx, '').replace(/^[\s:–-]+/, '').split(/[;,]/).map(norm).filter(Boolean);
          add(g5, list.length >= 3 && list.length <= 5 ? OK : WARN, (label === 'Abstract' ? 'Keywords' : 'Kata kunci') + ': ' + list.length, 'Pedoman: maksimal 5 kata kunci.');
        } else add(g5, WARN, (label === 'Abstract' ? 'Keywords' : 'Kata kunci') + ' tidak ditemukan');
        if (mode === 'laporan' && label === 'Abstrak' && !/kesimpulan|disimpulkan|hasil|menunjukkan/i.test(body)) add(g5, WARN, 'Abstrak laporan belum tampak memuat hasil & kesimpulan');
      }
      checkAbs(absIdx, 'Abstrak', /^kata\s*-?\s*kunci/i);
      if (mode === 'laporan') checkAbs(absEnIdx, 'Abstract', /^key\s*-?\s*words?/i);

      // ── 6. Gambar & tabel ──
      var g6 = rep.group('Gambar & tabel');
      var capRx = /^(Gambar|Tabel)\s+(\d+)\s*[.\-]\s*(\d+)/i;
      var caps = []; P.forEach(function (p, i) { if (!p.inTable && p.text.length < 300) { var m = p.text.match(capRx); if (m && !/\.{3,}|\t\s*\d+$/.test(p.raw)) caps.push({ i: i, kind: m[1].toLowerCase(), ch: m[2], no: m[2] + '.' + m[3], p: p }); } });
      var figs = 0, figNoCap = 0, tbls = 0, tblNoCap = 0;
      P.forEach(function (p, i) {
        if (i < bodyStart || i >= bodyEnd) return;
        if (p.drawing && !p.inTable) {
          figs++; var nxt = P.slice(i + 1, i + 3).filter(function (q) { return q.text; })[0];
          if (!nxt || !/^Gambar\s+\d/i.test(nxt.text)) figNoCap++;
        }
        if (p.table) {
          tbls++; var prev = null; for (var k = i - 1; k >= Math.max(0, i - 3); k--) if (P[k].text) { prev = P[k]; break; }
          if (!prev || !/^Tabel\s+\d/i.test(prev.text)) tblNoCap++;
        }
      });
      if (figs) add(g6, figNoCap ? WARN : OK, figs + ' gambar' + (figNoCap ? ', ' + figNoCap + ' tanpa keterangan tepat di bawahnya' : ', semua berketerangan di bawah'), 'Pedoman: keterangan gambar di bawah gambar, rata tengah, 1 spasi.');
      if (tbls) add(g6, tblNoCap ? WARN : OK, tbls + ' tabel' + (tblNoCap ? ', ' + tblNoCap + ' tanpa judul tepat di atasnya' : ', semua berjudul di atas'), 'Pedoman: judul tabel di atas tabel, rata tengah, 1 spasi.');
      var notCenter = caps.filter(function (c) { return c.p.jc !== 'center'; });
      if (notCenter.length) add(g6, WARN, notCenter.length + ' keterangan gambar/tabel belum rata tengah', 'Contoh: "' + notCenter[0].p.text.slice(0, 60) + '"');
      var wrongCh = caps.filter(function (c) { var b = null; babIdx.forEach(function (x) { if (x.i < c.i) b = x; }); return b && romanToInt(b.n) !== +c.ch; });
      if (wrongCh.length) add(g6, WARN, wrongCh.length + ' nomor gambar/tabel tidak sesuai nomor bab', 'Contoh: "' + wrongCh[0].p.text.slice(0, 50) + '". Pedoman: nomor mengikuti bab (Gambar 2.1 di Bab II).');
      var fullText = P.map(function (p) { return p.text; }).join('\n');
      var uncited = caps.filter(function (c) {
        var rx = new RegExp('\\b' + c.kind + '\\s+' + c.no.replace('.', '\\s*\\.\\s*') + '\\b', 'gi');
        var hits = (fullText.match(rx) || []).length; return hits < 2;
      });
      if (caps.length) add(g6, uncited.length ? WARN : OK, uncited.length ? uncited.length + ' gambar/tabel belum dirujuk di teks' : 'Semua gambar/tabel dirujuk di teks',
        uncited.length ? 'Belum dirujuk: ' + uncited.slice(0, 6).map(function (c) { return c.kind === 'gambar' ? 'Gambar ' + c.no : 'Tabel ' + c.no; }).join(', ') + (uncited.length > 6 ? ', …' : '') : '');
      if (!figs && !tbls && !caps.length) add(g6, INFO, 'Tidak ada gambar/tabel terdeteksi');

      // ── 7. Sitasi & daftar pustaka ──
      var g7 = rep.group('Sitasi & daftar pustaka (Harvard)');
      var bodyTxt = P.slice(bodyStart, bodyEnd).filter(function (p) { return !p.inTable; }).map(function (p) { return p.text; }).join('\n');
      var harv = (bodyTxt.match(/\(([A-Z][A-Za-z'’\-]+(\s+(dkk\.?|et\s+al\.?|dan|&)\s*[A-Z]?[A-Za-z'’\-]*)?,?\s+(19|20)\d{2}[a-z]?)(;\s*[^)]+)?\)/g) || []).length
        + (bodyTxt.match(/[A-Z][A-Za-z'’\-]+(\s+(dkk\.?|et\s+al\.?|dan|&)\s*[A-Z]?[A-Za-z'’\-]*)?\s+\((19|20)\d{2}[a-z]?\)/g) || []).length;
      var numeric = (bodyTxt.match(/\[\d+(\s*[,\-–]\s*\d+)*\]/g) || []).length;
      if (harv + numeric === 0) add(g7, BAD, 'Tidak ada sitasi terdeteksi di isi');
      else add(g7, numeric > harv ? BAD : OK, 'Sitasi Harvard: ' + harv + (numeric ? ', gaya nomor [1]: ' + numeric : ''), numeric > harv ? 'Pedoman: gaya Harvard (Nama, Tahun), mis. (Harunsyah, 2011), (Akrap dkk., 2010).' : '');
      var etal = (bodyTxt.match(/\bet\s+al\.?/g) || []).length;
      if (etal) add(g7, INFO, '"et al." dipakai ' + etal + '×', 'Contoh pedoman memakai "dkk" untuk teks berbahasa Indonesia.');
      var fieldCodes = /ADDIN\s+(ZOTERO|Mendeley|EN\.CITE|CSL_CITATION)/i.test(r[0]);
      add(g7, fieldCodes ? OK : WARN, fieldCodes ? 'Sitasi dibuat dengan reference manager' : 'Sitasi tampak diketik manual', 'Pedoman: wajib memakai reference manager (Mendeley, Zotero, EndNote, dll.).');
      if (dpIdx >= 0) {
        var refs = [];
        for (var i2 = dpIdx + 1; i2 < (lampIdx > dpIdx ? lampIdx : P.length); i2++) { var q = P[i2]; if (q.text.length > 25 && !q.inTable) refs.push(q); if (RX_BAB.test(q.text)) break; }
        if (!refs.length) add(g7, WARN, 'Daftar pustaka kosong / tidak terbaca');
        else {
          var years = refs.map(function (q) { var m = q.text.match(/\b(19|20)\d{2}\b/); return m ? +m[0] : null; }).filter(Boolean);
          var recent = years.filter(function (y) { return y >= THIS_YEAR - 10; }).length, pct = years.length ? Math.round(recent / years.length * 100) : 0;
          add(g7, INFO, refs.length + ' entri pustaka');
          add(g7, pct >= 70 ? OK : WARN, pct + '% pustaka terbit ≥ ' + (THIS_YEAR - 10), 'Pedoman: ±70% pustaka 10 tahun terakhir (jurnal terakreditasi/bereputasi).');
          var keys = refs.map(function (q) { return q.text.toLowerCase().replace(/[^a-z]/g, ''); }), unsorted = 0;
          for (var u = 1; u < keys.length; u++) if (keys[u] < keys[u - 1]) unsorted++;
          add(g7, unsorted ? WARN : OK, unsorted ? 'Urutan belum alfabetis (' + unsorted + ' entri)' : 'Urut alfabetis');
          var numbered = refs.filter(function (q) { return /^\[?\d+[\].]\s/.test(q.text); }).length;
          if (numbered) add(g7, BAD, numbered + ' entri pustaka bernomor', 'Pedoman: daftar pustaka tidak bernomor.');
          var hang = refs.filter(function (q) { return q.hanging && near(q.hanging, 1.27 * TW_CM, 40); }).length;
          add(g7, hang / refs.length > 0.8 ? OK : WARN, 'Hanging indent 1,27 cm: ' + hang + '/' + refs.length + ' entri');
          // cocokkan sitasi di teks dengan daftar pustaka
          var cited = {}; (bodyTxt.match(/[A-Z][A-Za-z'’\-]+(?=(\s+(dkk\.?|et\s+al\.?|dan\s+[A-Z][\w'’\-]+|&\s*[A-Z][\w'’\-]+))?,?\s+\(?(19|20)\d{2})/g) || []).forEach(function (n) { if (!/^(Gambar|Tabel|Bab|Tahun|Pada|Dalam|Menurut|Sejak|Hingga|Sampai|Juni|Juli|Mei|Maret|April|Januari|Februari|Agustus|September|Oktober|November|Desember)$/.test(n)) cited[n] = 1; });
          var dpTxt = refs.map(function (q) { return q.text; }).join('\n'), missing = Object.keys(cited).filter(function (n) { return dpTxt.indexOf(n) < 0; });
          if (missing.length) add(g7, WARN, missing.length + ' nama di sitasi tidak ditemukan di daftar pustaka', 'Periksa: ' + missing.slice(0, 8).join(', ') + (missing.length > 8 ? ', …' : ''));
        }
      } else add(g7, BAD, 'Bagian DAFTAR PUSTAKA tidak ditemukan');

      // ── 8. Bahasa ──
      var g8 = rep.group('Bahasa & gaya penulisan');
      var pron = {}, ex = [];
      bodyTxt.split(/(?<=[.!?])\s+/).forEach(function (s) {
        var m = s.match(/\b(saya|kami|kita|penulis|aku)\b/gi);
        if (m) { m.forEach(function (w) { w = w.toLowerCase(); pron[w] = (pron[w] || 0) + 1; }); var ss = s.slice(0, 140); if (ex.length < 3 && ex.indexOf(ss) < 0) ex.push(ss); }
      });
      var nP = Object.keys(pron).reduce(function (a, k) { return a + pron[k]; }, 0);
      add(g8, nP ? WARN : OK, nP ? 'Kata ganti orang pertama: ' + Object.keys(pron).map(function (k) { return k + ' (' + pron[k] + '×)'; }).join(', ') : 'Tidak ada kata ganti orang pertama',
        nP ? 'Pedoman: kalimat pasif, hindari saya/kami/kita/penulis. Contoh: “' + ex.join('” · “') + '”' : '');
      var imper = (bodyTxt.match(/(^|\.\s+)(Lakukan|Gunakan|Hitunglah|Perhatikan|Lihatlah|Pastikan)\b/g) || []).length;
      if (imper) add(g8, WARN, imper + ' kalimat perintah terdeteksi', 'Pedoman: hindari kalimat perintah.');
      var EN = ['software', 'hardware', 'output', 'input', 'database', 'machine learning', 'deep learning', 'dataset', 'training', 'testing', 'flowchart', 'framework', 'review', 'feedback', 'online', 'download', 'upload', 'website', 'user', 'update', 'random forest', 'surrogate', 'mesh', 'boundary condition', 'state of the art', 'cross section'];
      var nonItal = [];
      P.slice(bodyStart, bodyEnd).forEach(function (p) {
        (p.runs || []).forEach(function (r) { if (r.italic) return; var t = r.t.toLowerCase(); EN.forEach(function (w) { if (new RegExp('\\b' + w + '\\b').test(t) && nonItal.indexOf(w) < 0) nonItal.push(w); }); });
      });
      if (nonItal.length) add(g8, WARN, 'Istilah asing tidak dicetak miring: ' + nonItal.slice(0, 10).join(', '), 'Pedoman: istilah asing dicetak miring bila belum ada padanannya dalam bahasa Indonesia.');
      var dbl = (bodyTxt.match(/ {2,}/g) || []).length; if (dbl > 5) add(g8, INFO, dbl + ' spasi ganda di teks');
      var EYD = [[/\bdi\s+(lakukan|gunakan|peroleh|analisis|hitung|tentukan|buat|dapat|lihat)\b/gi, 'awalan "di-" seharusnya disambung (dilakukan, digunakan …)'], [/\bdimana\b/gi, '"dimana" → "di mana"/"yang"'], [/\bdisamping\b/gi, '"disamping" → "di samping"'], [/\bresiko\b/gi, '"resiko" → "risiko"'], [/\bsistim\b/gi, '"sistim" → "sistem"'], [/\b(di|meng|men)?analisa\b/gi, '"analisa" → "analisis"'], [/\bmerubah\b/gi, '"merubah" → "mengubah"'], [/\bobyek\b/gi, '"obyek" → "objek"']];
      EYD.forEach(function (e) { var n = (bodyTxt.match(e[0]) || []).length; if (n) add(g8, WARN, 'EYD: ' + e[1] + ' (' + n + '×)'); });

      return rep;
    });
  }
  function romanToInt(s) { var m = { I: 1, V: 5, X: 10 }, n = 0; for (var i = 0; i < s.length; i++) { var v = m[s[i]], nx = m[s[i + 1]]; n += nx > v ? -v : v; } return n; }

  // ───────────────────────── PPTX ─────────────────────────
  var SLIDE_TOPICS = [
    ['Judul, nama & NIM, pembimbing', /judul|pembimbing|nim\b|oleh/i],
    ['Latar belakang', /latar\s+belakang/i], ['Rumusan masalah', /rumusan|permasalahan/i], ['Tujuan', /tujuan/i],
    ['Batasan / ruang lingkup', /batasan|ruang\s+lingkup/i], ['Tinjauan pustaka / penelitian terdahulu', /tinjauan|terdahulu|landasan\s+teori|kajian\s+pustaka|state\s+of\s+the\s+art/i],
    ['Metodologi / diagram alir', /metod|diagram\s+alir|flowchart|tahap/i], ['Jadwal penelitian', /jadwal|timeline/i], ['Daftar pustaka', /daftar\s+pustaka|referensi|references/i]
  ];
  function checkPptx(zip, mode) {
    var slideFiles = zip.file(/^ppt\/slides\/slide\d+\.xml$/).sort(function (a, b) { return +a.name.match(/\d+/)[0] - +b.name.match(/\d+/)[0]; });
    return Promise.all(slideFiles.map(function (f) { return f.async('string'); })).then(function (xmls) {
      var rep = new Report('Presentasi ' + (mode === 'laporan' ? 'sidang' : 'seminar proposal'));
      var slides = xmls.map(function (x, i) {
        var d = parseXml(x), paras = d.getElementsByTagNameNS(A, 'p'), lines = [], sizes = [];
        for (var j = 0; j < paras.length; j++) { var t = ''; var ts = paras[j].getElementsByTagNameNS(A, 't'); for (var k = 0; k < ts.length; k++) t += ts[k].textContent; if (norm(t)) lines.push(norm(t)); }
        var rp = d.getElementsByTagNameNS(A, 'rPr'); for (var m = 0; m < rp.length; m++) { var sz = rp[m].getAttribute('sz'); if (sz) sizes.push(+sz / 100); }
        var pics = d.getElementsByTagNameNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'pic').length + (x.match(/<c:chart|graphicFrame/g) || []).length;
        var text = lines.join(' ');
        return { no: i + 1, lines: lines, text: text, words: words(text), sizes: sizes, pics: pics, title: lines[0] || '(tanpa judul)' };
      });
      var n = slides.length;
      var g1 = rep.group('Struktur isi');
      SLIDE_TOPICS.forEach(function (t) {
        if (mode === 'laporan' && /Jadwal/.test(t[0])) return;
        var hit = slides.filter(function (s) { return t[1].test(s.text); })[0];
        add(g1, hit ? OK : WARN, t[0] + (hit ? ' (slide ' + hit.no + ')' : ' — tidak ditemukan'));
      });
      if (mode === 'laporan') {
        [['Hasil & pembahasan', /hasil|pembahasan|analisis/i], ['Kesimpulan & saran', /kesimpulan|saran/i]].forEach(function (t) {
          var hit = slides.filter(function (s) { return t[1].test(s.text); })[0]; add(g1, hit ? OK : BAD, t[0] + (hit ? ' (slide ' + hit.no + ')' : ' — tidak ditemukan'));
        });
      }
      var g2 = rep.group('Kepadatan & keterbacaan (saran umum)');
      var lo = mode === 'laporan' ? 15 : 10, hi = mode === 'laporan' ? 30 : 20;
      add(g2, n >= lo && n <= hi ? OK : WARN, n + ' slide', 'Saran: ' + lo + '–' + hi + ' slide untuk ±' + (mode === 'laporan' ? '20–25' : '10–15') + ' menit (~1 menit/slide). Pedoman ITK tidak menetapkan jumlah slide.');
      var dense = slides.filter(function (s) { return s.words > 80; });
      add(g2, dense.length ? WARN : OK, dense.length ? dense.length + ' slide terlalu padat (>80 kata)' : 'Kepadatan teks wajar', dense.length ? 'Slide: ' + dense.map(function (s) { return s.no + ' (' + s.words + ' kata)'; }).join(', ') + '. Ubah jadi poin singkat, diagram, atau tabel.' : '');
      var longLines = slides.filter(function (s) { return s.lines.some(function (l) { return words(l) > 30; }); });
      if (longLines.length) add(g2, WARN, longLines.length + ' slide berisi paragraf panjang (>30 kata per poin)', 'Slide: ' + longLines.map(function (s) { return s.no; }).join(', '));
      var small = slides.filter(function (s) { return s.sizes.some(function (z) { return z < 14; }); });
      add(g2, small.length ? WARN : OK, small.length ? small.length + ' slide memakai huruf < 14 pt' : 'Ukuran huruf eksplisit ≥ 14 pt', small.length ? 'Slide: ' + small.map(function (s) { return s.no + ' (min ' + Math.min.apply(null, s.sizes) + ' pt)'; }).join(', ') + '. Saran: isi ≥ 18 pt, keterangan ≥ 14 pt.' : '');
      var textOnly = slides.filter(function (s, i) { return i > 0 && !s.pics && s.words > 40; }).length;
      add(g2, textOnly > n * 0.6 ? WARN : OK, (n - textOnly) + '/' + n + ' slide memakai visual atau teks ringkas', textOnly > n * 0.6 ? 'Tambahkan diagram alir, peta lokasi, grafik, atau tabel ringkas.' : '');
      var g3 = rep.group('Sitasi pada slide');
      var cit = slides.filter(function (s) { return /\(?[A-Z][A-Za-z'’\-]+(\s+(dkk\.?|et\s+al\.?|dan|&)\s*[A-Za-z]*)?,?\s+\(?(19|20)\d{2}\)?/.test(s.text); }).length;
      add(g3, cit ? OK : WARN, cit ? cit + ' slide memuat sitasi (Nama, Tahun)' : 'Tidak ada sitasi di slide', 'Gambar/data/teori dari sumber lain perlu dicantumkan sumbernya (gaya Harvard).');
      var g4 = rep.group('Penilaian presentasi menurut pedoman');
      add(g4, INFO, 'Bobot nilai presentasi: materi slide 20%, cara penyampaian 40%, penguasaan materi 40%', 'Nilai seminar proposal sendiri ditentukan dari naskah proposal (100%). Draf dan undangan diserahkan paling lambat 3 hari sebelum seminar.');
      rep.outline = slides.map(function (s) { return s.no + '. ' + s.title.slice(0, 80) + ' — ' + s.words + ' kata'; });
      return rep;
    });
  }

  // ───────────────────────── UI ─────────────────────────
  var ICON = { ok: '✅', warn: '⚠️', bad: '❌', info: 'ℹ️' };
  function render(root, rep, fname) {
    var c = { ok: 0, warn: 0, bad: 0 };
    rep.groups.forEach(function (g) { g.items.forEach(function (it) { if (c[it.s] != null) c[it.s]++; }); });
    var tot = c.ok + c.warn + c.bad, score = tot ? Math.round((c.ok + c.warn * 0.5) / tot * 100) : 0;
    var h = '<div class="cks-sum"><div class="cks-score" style="--p:' + score + '"><span>' + score + '</span></div><div><div class="cks-ttl">' + esc(rep.title) + '</div><div class="cks-file">' + esc(fname) + '</div>' +
      '<div class="cks-cnt"><b>' + c.ok + '</b> sesuai · <b>' + c.warn + '</b> perlu dicek · <b>' + c.bad + '</b> belum sesuai</div></div></div>';
    rep.groups.forEach(function (g) {
      if (!g.items.length) return;
      h += '<details class="cks-g" open><summary>' + esc(g.name) + '</summary><ul>';
      g.items.forEach(function (it) { h += '<li class="cks-' + it.s + '"><span>' + ICON[it.s] + '</span><div><div>' + esc(it.l) + '</div>' + (it.d ? '<small>' + esc(it.d) + '</small>' : '') + '</div></li>'; });
      h += '</ul></details>';
    });
    if (rep.outline) h += '<details class="cks-g"><summary>Kerangka slide</summary><ol class="cks-ol">' + rep.outline.map(function (l) { return '<li>' + esc(l.replace(/^\d+\.\s/, '')) + '</li>'; }).join('') + '</ol></details>';
    h += '<div class="cks-act"><button type="button" data-cks-dl>Unduh hasil koreksi (.txt)</button><button type="button" data-cks-copy>Salin</button></div>';
    h += '<p class="cks-note">Pemeriksaan otomatis ini hanya menilai format dan kelengkapan berdasarkan Panduan Tugas Akhir ITK. Substansi, kebaruan, dan ketepatan metode tetap perlu ditinjau dosen pembimbing.</p>';
    root.innerHTML = h;
    var txt = toText(rep, fname, score);
    root.querySelector('[data-cks-dl]').onclick = function () {
      var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([txt], { type: 'text/plain;charset=utf-8' }));
      a.download = 'koreksi-' + fname.replace(/\.[^.]+$/, '') + '.txt'; a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); }, 1000);
    };
    root.querySelector('[data-cks-copy]').onclick = function (e) { navigator.clipboard.writeText(txt).then(function () { e.target.textContent = 'Tersalin ✓'; }); };
  }
  function toText(rep, fname, score) {
    var T = { ok: '[OK]   ', warn: '[CEK]  ', bad: '[PERBAIKI]', info: '[INFO] ' }, s = 'KOREKSI SINGKAT — ' + rep.title + '\nFile: ' + fname + '\nSkor format: ' + score + '/100\nTanggal: ' + new Date().toLocaleDateString('id-ID') + '\nAcuan: Panduan Tugas Akhir Institut Teknologi Kalimantan (2020)\n';
    rep.groups.forEach(function (g) { s += '\n== ' + g.name + ' ==\n'; g.items.forEach(function (it) { s += T[it.s] + ' ' + it.l + (it.d ? '\n          ' + it.d : '') + '\n'; }); });
    return s;
  }

  function init(root) {
    var input = root.querySelector('[data-cks-file]'), out = root.querySelector('[data-cks-out]'), drop = root.querySelector('[data-cks-drop]');
    function run(file) {
      if (!file) return;
      var mode = (root.querySelector('[name="cks-mode"]:checked') || {}).value || 'proposal', ext = file.name.split('.').pop().toLowerCase();
      if (ext !== 'docx' && ext !== 'pptx') { out.innerHTML = '<p class="cks-err">Format belum didukung. Unggah .docx (naskah) atau .pptx (presentasi). File PDF/DOC lama: simpan ulang sebagai .docx dari Word.</p>'; return; }
      if (typeof JSZip === 'undefined') { out.innerHTML = '<p class="cks-err">Pustaka JSZip gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.</p>'; return; }
      out.innerHTML = '<p class="cks-load">Memeriksa <b>' + esc(file.name) + '</b>…</p>';
      JSZip.loadAsync(file).then(function (zip) {
        if (ext === 'docx') { if (!zip.file('word/document.xml')) throw new Error('Bukan file Word yang valid.'); return checkDocx(zip, mode); }
        return checkPptx(zip, mode);
      }).then(function (rep) { render(out, rep, file.name); out.scrollIntoView({ behavior: 'smooth', block: 'start' }); })
        .catch(function (e) { console.error(e); out.innerHTML = '<p class="cks-err">Gagal membaca file: ' + esc(e.message || e) + '</p>'; });
    }
    input.addEventListener('change', function () { run(input.files[0]); });
    ['dragover', 'dragenter'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('is-over'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('is-over'); }); });
    drop.addEventListener('drop', function (e) { run(e.dataTransfer.files[0]); });
  }

  window.CekSkripsi = { checkDocx: checkDocx, checkPptx: checkPptx, toText: toText };
  function boot() { document.querySelectorAll('[data-cks]').forEach(init); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
