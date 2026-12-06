---
permalink: /paparan/
title: "Paparan"
excerpt: "Kumpulan file presentasi dan paparan yang dapat diunduh."
author_profile: true
---

Kumpulan file presentasi dan paparan dari kuliah, seminar, workshop, dan kegiatan pengabdian. Silakan diunduh untuk keperluan belajar; mohon cantumkan sumber bila digunakan ulang.

{% assign items = site.data.paparan | sort: "tanggal" | reverse %}
{% assign cats = items | map: "kategori" | uniq | sort %}

<style>
.ppr{--ppr-bd:#e2e8f0;--ppr-bg:#fff;--ppr-mut:#64748b;--ppr-acc:#2563eb;--ppr-chip:#f1f5f9;font-size:.95rem}
html[data-theme="dark"] .ppr{--ppr-bd:#334155;--ppr-bg:#0f172a;--ppr-mut:#94a3b8;--ppr-acc:#60a5fa;--ppr-chip:#1e293b}
.ppr-bar{display:flex;flex-wrap:wrap;gap:.5rem;align-items:center;margin:1rem 0 1.25rem}
.ppr-bar input{flex:1 1 220px;padding:.55rem .8rem;border:1px solid var(--ppr-bd);border-radius:.5rem;background:var(--ppr-bg);color:inherit}
.ppr-chipbtn{padding:.35rem .8rem;border-radius:999px;border:1px solid var(--ppr-bd);background:var(--ppr-chip);color:inherit;cursor:pointer;font-size:.85rem}
.ppr-chipbtn[aria-pressed="true"]{background:var(--ppr-acc);border-color:var(--ppr-acc);color:#fff}
.ppr-grid{display:grid;gap:1rem;grid-template-columns:repeat(auto-fill,minmax(280px,1fr))}
.ppr-card{border:1px solid var(--ppr-bd);border-radius:.75rem;padding:1rem 1.1rem;background:var(--ppr-bg);display:flex;flex-direction:column;gap:.45rem}
.ppr-meta{display:flex;flex-wrap:wrap;gap:.4rem;font-size:.78rem;color:var(--ppr-mut)}
.ppr-tag{background:var(--ppr-chip);border-radius:.35rem;padding:.1rem .45rem}
.ppr-fmt{font-weight:700;color:var(--ppr-acc)}
.ppr-card h3{margin:0!important;font-size:1.05rem;line-height:1.35}
.ppr-card p{margin:0!important;color:var(--ppr-mut);font-size:.88rem}
.ppr-dl{margin-top:auto;align-self:flex-start;display:inline-flex;gap:.4rem;align-items:center;padding:.45rem .9rem;border-radius:.5rem;background:var(--ppr-acc);color:#fff!important;text-decoration:none!important;font-weight:600;font-size:.88rem}
.ppr-empty{padding:2rem;text-align:center;color:var(--ppr-mut);border:1px dashed var(--ppr-bd);border-radius:.75rem}
</style>

<div class="ppr" data-ppr>
<div class="ppr-bar">
<input type="search" placeholder="Cari judul, mata kuliah, atau acara…" aria-label="Cari paparan" data-ppr-q>
<button type="button" class="ppr-chipbtn" aria-pressed="true" data-ppr-cat="">Semua</button>
{%- for cat in cats %}
<button type="button" class="ppr-chipbtn" aria-pressed="false" data-ppr-cat="{{ cat }}">{{ cat }}</button>
{%- endfor %}
</div>
{%- if items.size > 0 %}
<div class="ppr-grid">
{%- for it in items %}
{%- assign src_path = it.file | default: it.url | default: "" -%}
{%- assign ext = src_path | split: "." | last | upcase -%}
{%- assign fmt = it.format | default: ext | upcase -%}
{%- capture search %}{{ it.judul }} {{ it.acara }} {{ it.kategori }} {{ it.deskripsi }}{% endcapture -%}
<div class="ppr-card" data-ppr-item data-cat="{{ it.kategori }}" data-search="{{ search | downcase | escape }}">
<div class="ppr-meta">
{%- if fmt != "" %}<span class="ppr-fmt">{{ fmt }}</span>{% endif -%}
{%- if it.kategori %}<span class="ppr-tag">{{ it.kategori }}</span>{% endif -%}
{%- if it.tanggal %}<span>{{ it.tanggal | date: "%-d %b %Y" }}</span>{% endif -%}
{%- if it.ukuran %}<span>· {{ it.ukuran }}</span>{% endif -%}
</div>
<h3>{{ it.judul }}</h3>
{%- if it.acara %}<p><strong>{{ it.acara }}</strong></p>{% endif -%}
{%- if it.deskripsi %}<p>{{ it.deskripsi }}</p>{% endif -%}
{%- if it.file %}
<a class="ppr-dl" href="{{ it.file | relative_url }}" download>⬇ Unduh</a>
{%- elsif it.url %}
<a class="ppr-dl" href="{{ it.url }}" target="_blank" rel="noopener">⬇ Buka / Unduh</a>
{%- endif %}
</div>
{%- endfor %}
</div>
<div class="ppr-empty" data-ppr-none hidden>Tidak ada paparan yang cocok dengan pencarian.</div>
{%- else %}
<div class="ppr-empty">Belum ada paparan. Tambahkan entri di <code>_data/paparan.yml</code>.</div>
{%- endif %}
</div>

<script>
(function(){
  document.querySelectorAll('[data-ppr]').forEach(function(root){
    var q = root.querySelector('[data-ppr-q]'), cat = '';
    var items = root.querySelectorAll('[data-ppr-item]'), none = root.querySelector('[data-ppr-none]');
    function apply(){
      var t = (q.value || '').toLowerCase().trim(), shown = 0;
      items.forEach(function(el){
        var ok = (!cat || el.dataset.cat === cat) && (!t || el.dataset.search.indexOf(t) > -1);
        el.hidden = !ok; if (ok) shown++;
      });
      if (none) none.hidden = shown > 0;
    }
    q.addEventListener('input', apply);
    root.querySelectorAll('[data-ppr-cat]').forEach(function(b){
      b.addEventListener('click', function(){
        cat = b.dataset.pprCat;
        root.querySelectorAll('[data-ppr-cat]').forEach(function(x){ x.setAttribute('aria-pressed', x === b); });
        apply();
      });
    });
  });
})();
</script>
