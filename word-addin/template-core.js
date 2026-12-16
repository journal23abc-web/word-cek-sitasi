/* ============================================================
   TEMPLATE CORE — Cek Template (setara "Preliminary Check" di cek-sitasi web), dihitung
   dengan aturan hitung kata Microsoft Word.

     - jumlah kata Abstrak, Introduction, Results and Discussion, Conclusion, dan total;
     - "How to cite": rentang halaman vs halaman sebenarnya, kesesuaian judul, plus
       tahun/volume/nomor/DOI/jurnal vs header dan penulis vs byline;
     - kata kunci: jumlah & urutan alfabetis.

   ATURAN HITUNG KATA WORD (dipakai countWords):
     - kata dipisahkan spasi apa pun (spasi, tab, ganti baris, akhir paragraf, spasi tak-putus);
     - en dash (–) dan em dash (—) juga pemisah: "2023–2024" = 2 kata, "policy–practice" = 2;
       dash yang berdiri sendiri (" – ") tidak dihitung;
     - tanda hubung (-), garis miring (/), dan tanda baca lain TIDAK memisah: "self-efficacy",
       "Originality/Value" = 1 kata; token tanda baca yang berdiri sendiri ("-", "&", "…") = 1 kata;
     - kode field, teks terhapus (Track Changes), teks tersembunyi, dan nomor daftar otomatis
       tidak dihitung; hasil field (mis. sitasi Zotero) dihitung;
     - total dokumen = badan (termasuk tabel) + kotak teks + catatan kaki + catatan akhir,
       seperti bilah status Word dengan "Include textboxes, footnotes and endnotes";
       header & footer tidak dihitung.

   Murni: tanpa Office.js. Diuji di test/template.test.js dengan dua naskah contoh.
   ============================================================ */
(function (root) {
  'use strict';

  // ---------- HITUNG KATA ----------
  var SEP = /[\s –—]+/;
  var INVISIBLE = /^[​-‏⁠-⁤﻿­]*$/;
  function countWords(text) {
    var parts = String(text || '').split(SEP), n = 0;
    for (var i = 0; i < parts.length; i++) if (parts[i] && !INVISIBLE.test(parts[i])) n++;
    return n;
  }

  function clean(t) { return String(t || '').replace(/[​-‏⁠-⁤﻿]/g, '').replace(/[\s ]+/g, ' ').trim(); }
  function fold(t) {
    return clean(t).normalize('NFC')
      .replace(/[‘’‚‛′`´]/g, "'").replace(/[“”„″]/g, '"')
      .replace(/[‐-―−]/g, '-').replace(/\s*-\s*/g, '-').replace(/\s*:\s*/g, ': ')
      .replace(/[.\s]+$/, '');
  }
  function words(t) { return fold(t).toLowerCase().split(/[^\p{L}\p{N}']+/u).filter(Boolean); }

  // ---------- STRUKTUR ----------
  var KNOWN = [
    ['introduction', 'Introduction', /^(introduction|pendahuluan|latar\s+belakang)$/i],
    ['literature', 'Literature Review', /^(literature\s+review|theoretical\s+(framework|background)|kajian\s+(pustaka|teori)|tinjauan\s+pustaka|landasan\s+teori)$/i],
    ['method', 'Method', /^((research\s+)?methods?|methodology|research\s+design|materials?\s+and\s+methods?|metode(\s+penelitian)?|metodologi(\s+penelitian)?)$/i],
    ['results_discussion', 'Results and Discussion', /^((research\s+)?results?\s+(and|&)\s+discussions?|findings\s+(and|&)\s+discussions?|hasil(\s+penelitian)?\s+dan\s+pembahasan)$/i],
    ['results', 'Results', /^((research\s+)?results?|findings?|hasil(\s+penelitian)?|temuan(\s+penelitian)?)$/i],
    ['discussion', 'Discussion', /^(discussions?|pembahasan|diskusi)$/i],
    ['conclusion', 'Conclusion', /^(conclusions?(\s+(and|&)\s+(suggestions?|recommendations?|implications?))?|concluding\s+remarks|kesimpulan(\s+dan\s+saran)?|simpulan(\s+dan\s+saran)?|penutup)$/i],
    ['acknowledgment', 'Acknowledgment', /^(acknowledge?ments?|ucapan\s+terima\s*kasih)$/i],
    ['references', 'References', /^(references?|reference\s+list|bibliography|daftar\s+(pustaka|referensi|rujukan)|referensi|rujukan)$/i],
    // Bagian sesudah daftar pustaka (tabel/gambar di akhir naskah, lampiran) — memotong bagian References.
    ['appendix', 'Tables, Figures & Appendix', /^(appendix|appendices|lampiran|tables?(\s+(and|&)\s+figures?)?|figures?(\s+(and|&)\s+tables?)?|tabel(\s+dan\s+gambar)?|gambar(\s+dan\s+tabel)?|supplementary(\s+materials?)?)$/i]
  ];
  var NUM_TOP = /^(?:(?:bab|chapter|section)\s+)?(?:\d{1,2}|[IVXLC]{1,5})(?:[.)]|\s)\s*(?=\p{L})/u;
  var NUM_SUB = /^\d{1,2}\.\d/;
  function headingName(t) { return clean(t).replace(NUM_TOP, '').replace(/[:.]\s*$/, '').trim(); }
  function knownKey(t) {
    var n = headingName(t);
    for (var i = 0; i < KNOWN.length; i++) if (KNOWN[i][2].test(n)) return { key: KNOWN[i][0], label: KNOWN[i][1] };
    return null;
  }
  function isAllCaps(t) { var l = t.replace(/[^\p{L}]/gu, ''); return l.length >= 4 && l === l.toUpperCase() && l !== l.toLowerCase(); }
  function looksHeadingShape(p) {
    var t = clean(p.text);
    if (!t || p.cell) return false;
    var n = countWords(t);
    if (n > 10 || /[.;,]$/.test(t) && !/^\d+\.$/.test(t)) return false;
    if (/^(table|figure|fig\.|tabel|gambar|chart|grafik)\s*\d/i.test(t)) return false;
    return true;
  }
  function headingClass(p) {
    var t = clean(p.text);
    return { caps: isAllCaps(headingName(t)), num: NUM_TOP.test(t) && !NUM_SUB.test(t), style: p.style || null, outline: p.outline, bold: !!p.bold };
  }
  function sameClass(a, b) {
    if (a.outline === 0) return b.outline === 0 || (!!a.style && b.style === a.style);
    if (a.caps) return b.caps && (!a.num || b.num);
    if (a.num) return b.num;
    if (a.style && !/^(normal|[a-z]*body)/i.test(a.style)) return b.style === a.style;
    return b.bold === a.bold && false; // tanpa penanda yang jelas: hanya nama yang dikenal
  }

  // Heading utama: dicari contoh dari "Introduction", lalu semua paragraf pendek yang
  // berformat sama (ALL CAPS / nomor tingkat 1 / gaya Heading 1) dianggap heading utama.
  function detectHeadings(body) {
    var cands = [];
    body.forEach(function (p, i) {
      if (!looksHeadingShape(p)) return;
      var k = knownKey(p.text), c = headingClass(p);
      var signal = c.caps || c.num || c.outline === 0 || (p.style && /heading\s*1|^judul\s*1$|^1$/i.test(p.style)) || p.bold;
      if (k && signal) cands.push({ index: i, key: k.key, label: k.label, cls: c });
    });
    var intro = cands.filter(function (c) { return c.key === 'introduction'; })[0] || cands[0];
    if (!intro) return [];
    var heads = [];
    body.forEach(function (p, i) {
      if (i < intro.index || !looksHeadingShape(p)) return;
      var k = knownKey(p.text), c = headingClass(p);
      var match = sameClass(intro.cls, c);
      var endMatter = k && (k.key === 'references' || k.key === 'acknowledgment' || k.key === 'appendix');
      if (!match && !endMatter && !(k && (c.caps || c.num || c.outline === 0 || c.bold) && (intro.cls.caps === c.caps))) return;
      if (!k && countWords(p.text) > 8) return;
      heads.push({ index: i, key: k ? k.key : 'other', label: k ? k.label : headingName(p.text), text: clean(p.text) });
    });
    return heads;
  }

  function sum(list, f) { return list.reduce(function (n, x) { return n + f(x); }, 0); }

  function sectionStats(body, heads, opts) {
    return heads.map(function (h, i) {
      var end = i + 1 < heads.length ? heads[i + 1].index : body.length;
      var ps = body.slice(h.index + 1, end);
      var tableWords = sum(ps.filter(function (p) { return p.cell; }), function (p) { return countWords(p.countText); });
      var textWords = sum(ps.filter(function (p) { return !p.cell; }), function (p) { return countWords(p.countText); });
      return { key: h.key, label: h.label, heading: h.text, index: h.index, end: end,
        words: textWords + (opts.countTables !== false ? tableWords : 0), textWords: textWords, tableWords: tableWords };
    });
  }

  // ---------- ABSTRAK & KATA KUNCI ----------
  var ABS_RE = /^\s*(abstract|abstrak)\b\s*[:.\-–—]?\s*/i;
  var KW_RE = /^\s*(key\s*words?|kata[\s-]*kunci|index\s+terms)\b\s*[:.\-–—]?\s*/i;
  var STOP_RE = /^\s*(this\s+is\s+an\s+open[\s-]access|open\s+access|copyright|©|\(c\)\s*\d{4}|received\b|revised\b|accepted\b|published\b|available\s+online|article\s+(history|info)|history\b|to\s+cite|how\s+to\s+cite|cite\s+this|doi\b|https?:\/\/doi|corresponding|correspondence|e-?mail\b|abstract\b|abstrak\b|key\s*words?\b|kata[\s-]*kunci\b|jel\b|introduction\b|pendahuluan\b)/i;

  function cellParas(body, key) { var out = []; body.forEach(function (p, i) { if (p.cell && p.cell.key === key) out.push(i); }); return out; }

  function findAbstract(body, limitIndex) {
    for (var i = 0; i < Math.min(body.length, limitIndex); i++) {
      var t = body[i].text, m = ABS_RE.exec(t.replace(/^[​﻿\s]+/, ''));
      if (!m || countWords(t) > 3 && clean(t.slice(m[0].length)).length < 1) continue;
      var lead = t.length - t.replace(/^[​﻿\s]+/, '').length;
      var head = { index: i, text: clean(t) };
      var parts = [], rest = t.slice(lead + m[0].length);
      if (countWords(rest) >= 5) parts.push({ index: i, offset: lead + m[0].length, text: rest, countText: body[i].countText.slice(lead + m[0].length) });
      var p = body[i], idx;
      function take(list) {
        for (var k = 0; k < list.length; k++) {
          var q = body[list[k]];
          if (!clean(q.text)) { if (parts.length && !p.cell) break; continue; }
          if (STOP_RE.test(clean(q.text)) || (!p.cell && looksHeadingShape(q) && (knownKey(q.text) || isAllCaps(q.text)))) break;
          parts.push({ index: list[k], offset: 0, text: q.text, countText: q.countText });
        }
      }
      if (p.cell) {
        idx = cellParas(body, p.cell.key).filter(function (j) { return j > i; });
        take(idx);
        if (!parts.length) {
          // Judul "ABSTRACT" di sel sendiri → isi ada di sel kolom yang sama pada baris berikutnya.
          var keys = {};
          body.forEach(function (q, j) { if (q.cell && q.cell.table === p.cell.table && q.cell.row > p.cell.row && q.cell.gridCol === p.cell.gridCol && !keys[q.cell.key] && clean(q.text)) keys[q.cell.key] = j; });
          var next = Object.keys(keys).sort(function (a, b) { return keys[a] - keys[b]; })[0];
          if (next) take(cellParas(body, next));
        }
      } else {
        idx = []; for (var j = i + 1; j < body.length; j++) idx.push(j);
        take(idx);
      }
      return { heading: head, parts: parts, words: sum(parts, function (x) { return countWords(x.countText); }) };
    }
    return null;
  }

  function findKeywords(body, limitIndex) {
    for (var i = 0; i < Math.min(body.length, limitIndex); i++) {
      var t = body[i].text, lead = t.length - t.replace(/^[​﻿\s]+/, '').length, m = KW_RE.exec(t.slice(lead));
      if (!m) continue;
      var segs = []; // { index, offset, text }
      var rest = t.slice(lead + m[0].length);
      if (clean(rest)) segs.push({ index: i, offset: lead + m[0].length, text: rest });
      var p = body[i], list = [];
      if (p.cell) list = cellParas(body, p.cell.key).filter(function (j) { return j > i; });
      else if (!segs.length) for (var j = i + 1; j < Math.min(body.length, i + 12); j++) list.push(j);
      for (var k = 0; k < list.length; k++) {
        var q = body[list[k]];
        if (!clean(q.text)) { if (segs.length) break; continue; }
        if (STOP_RE.test(clean(q.text)) || (!p.cell && looksHeadingShape(q) && knownKey(q.text))) break;
        segs.push({ index: list[k], offset: 0, text: q.text });
      }
      var joined = segs.map(function (s) { return s.text; }).join(' ');
      var sep = /;/.test(joined) ? ';' : ',';
      var items = [];
      segs.forEach(function (s) {
        var re = new RegExp('[^' + sep + ']+', 'g'), mm;
        while ((mm = re.exec(s.text))) {
          var raw = mm[0], core = raw.replace(/^[\s ​]+/, ''), off = mm.index + (raw.length - core.length);
          core = core.replace(/[\s .]+$/, '');
          if (!core || !/[\p{L}\p{N}]/u.test(core)) continue;
          items.push({ text: core, index: s.index, offset: s.offset + off });
        }
      });
      return { heading: { index: i, text: clean(t) }, items: items, separator: sep };
    }
    return null;
  }

  var collator = typeof Intl !== 'undefined' ? new Intl.Collator('en', { sensitivity: 'base', numeric: true }) : null;
  function cmp(a, b) {
    var x = a.replace(/^[^\p{L}\p{N}]+/u, ''), y = b.replace(/^[^\p{L}\p{N}]+/u, '');
    return collator ? collator.compare(x, y) : x.toLowerCase().localeCompare(y.toLowerCase());
  }

  // ---------- JUDUL & BYLINE ----------
  var META_RE = /\b(vol(ume)?\.?\s*\d|issn|e-issn|p-issn|https?:\/\/|doi|journal\s+of|jurnal\s+\p{L}+\s*(vol|issn))/iu;
  function findTitle(body, stopIndex) {
    var cands = [];
    for (var i = 0; i < Math.min(body.length, stopIndex); i++) {
      var p = body[i], t = clean(p.text);
      if (!t || p.cell || countWords(t) < 3 || META_RE.test(t) || ABS_RE.test(t) || KW_RE.test(t)) continue;
      if (/@|^\s*[\d,*†]+\s*\p{Lu}|\b(corresponding|correspondence)\b/iu.test(t)) continue;
      cands.push({ index: i, text: t, size: p.size || 0, bold: p.bold });
      if (cands.length >= 4) break;
    }
    if (!cands.length) return null;
    var best = cands[0];
    cands.forEach(function (c) { if (c.size > best.size) best = c; });
    return best;
  }

  var AFFIL_RE = /@|\b(universit\w*|institut\w*|faculty|fakultas|department|departemen|laborator\w*|school|college|academy|akademi|politeknik|polytechnic|center|centre|ministry|kementerian|correspond\w*|e-?mail|orcid|indonesia|india|china|korea|malaysia)\b/i;
  function bylineNames(body, from, to) {
    var names = [];
    for (var i = from; i < to; i++) {
      var t = clean(body[i].text);
      if (t && (STOP_RE.test(t) || /^(article\s+(info|history|information)|info\s+artikel)\b/i.test(t))) break;
      if (/^[\d\s,*†‡]+\p{L}/u.test(t)) continue; // baris afiliasi bernomor ("1Policy Research …")
      if (!t || AFFIL_RE.test(t) || ABS_RE.test(t) || KW_RE.test(t) || STOP_RE.test(t) || isAllCaps(t) && countWords(t) <= 3 && /article|info|history/i.test(t)) continue;
      t.split(/\s*(?:,|;|\s&\s|\band\b|\bdan\b)\s*/).forEach(function (raw) {
        var n = raw.replace(/[^\p{L}\s'’.-]+/gu, ' ').replace(/\s+/g, ' ').trim();
        var toks = n.split(' ').filter(Boolean);
        if (toks.length < 1 || toks.length > 5) return;
        if (!toks.every(function (w) { return /^\p{Lu}[\p{L}'’.-]*$/u.test(w); })) return;
        names.push({ name: n, tokens: toks, index: i });
      });
    }
    return names;
  }

  // ---------- HALAMAN JUDUL ----------
  // Nomor afiliasi: "Nama1*, Nama2, Nama3" ↔ baris afiliasi "1…", "2…", "1,2…".
  function affiliationNumbers(body, from, to) {
    var authors = [], affils = [];
    for (var i = from; i < to; i++) {
      var t = clean(body[i].text);
      if (!t || STOP_RE.test(t) || /^(article\s+(info|history|information)|info\s+artikel)\b/i.test(t)) { if (t) break; continue; }
      var lead = /^([\d\s,*]+)(?=\p{L})/u.exec(t);
      if (lead && /\d/.test(lead[1])) {
        if (/@|corresponding|e-?mail/i.test(t)) continue;
        affils.push({ index: i, nums: lead[1].match(/\d+/g).map(Number), text: t });
        continue;
      }
      if (AFFIL_RE.test(t)) continue;
      var re = /\p{L}([\d][\d,\s]*)[^\p{L}\p{N}\s,;&]*(?=\s*(?:,|;|&|\band\b|\bdan\b|$))/gu, m, found = [];
      while ((m = re.exec(t))) found.push(m[1].match(/\d+/g).map(Number));
      if (found.length) found.forEach(function (n) { authors.push({ index: i, nums: n }); });
    }
    return { authors: authors, affils: affils };
  }
  var JOURNAL_NAME_RE = /(?:\b(?:[\p{Lu}][\p{L}&-]*|and|of|the|in|for|on|dan)\s+){0,7}Journal\b(?:,?\s+(?:of|on|for|in|and|the|[\p{Lu}&][\p{L}&-]*))*|\bJurnal(?:,?\s+(?:[\p{Lu}][\p{L}&-]*|dan|dan\s+[\p{Lu}][\p{L}-]*))+/gu;
  function cleanJournal(j) { return clean(String(j || '').split(/,\s*(?:\d|X\b|X\(|vol\.)/i)[0]).replace(/[.,\s]+$/, ''); }
  function sameJournal(a, b) { var x = fold(a).toLowerCase(), y = fold(b).toLowerCase(); return similarity(a, b) >= 0.6 || x.indexOf(y) === 0 || y.indexOf(x) === 0; }
  function journalNames(text) {
    var out = [];
    String(text || '').split(/\n/).forEach(function (line) {
      var m; JOURNAL_NAME_RE.lastIndex = 0;
      while ((m = JOURNAL_NAME_RE.exec(line))) {
        var n = clean(m[0]).replace(/\s+(Vol(ume)?|No|Issue|Nomor|E-ISSN|P-ISSN|ISSN|Homepage|Website)\b.*$/i, '').replace(/^(?:the|and|of|in)\s+/i, '').trim();
        if (countWords(n) < 2 || /^Journal\s+Homepage/i.test(n)) continue;
        if (!out.some(function (x) { return similarity(x, n) >= 0.8; })) out.push(n);
      }
    });
    return out;
  }
  function frontMatterChecks(model, body, title, stop, cite, hft) {
    var out = [];
    if (title) {
      var an = affiliationNumbers(body, title.index + 1, stop);
      if (an.authors.length && an.affils.length) {
        var used = {}, listed = {}, dup = {}, probs = [];
        an.authors.forEach(function (a) { a.nums.forEach(function (n) { used[n] = true; }); });
        // Nomor sama di dua baris hanya masalah bila ISI afiliasinya berbeda — tata letak tabel per
        // penulis wajar mengulang afiliasi yang sama.
        function affKey(t) { return fold(t.replace(/^[\d\s,*]+/, '')).toLowerCase(); }
        var textOf = {};
        an.affils.forEach(function (a) { a.nums.forEach(function (n) {
          if (listed[n] == null) { listed[n] = a.index; textOf[n] = affKey(a.text); }
          else if (textOf[n] !== affKey(a.text)) dup[n] = a.index;
        }); });
        var missing = Object.keys(used).filter(function (n) { return listed[n] == null; });
        var unused = Object.keys(listed).filter(function (n) { return !used[n]; });
        var dups = Object.keys(dup);
        if (dups.length) probs.push('Nomor afiliasi ' + dups.join(', ') + ' dipakai di lebih dari satu baris afiliasi.');
        if (missing.length) probs.push('Penulis bernomor ' + missing.join(', ') + ' tidak punya baris afiliasi dengan nomor itu.');
        if (unused.length) probs.push('Afiliasi nomor ' + unused.join(', ') + ' tidak dipakai penulis mana pun.');
        var anchor = dups.length ? dup[dups[0]] : missing.length ? an.affils[an.affils.length - 1].index : unused.length ? listed[unused[0]] : an.affils[0].index;
        out.push({ id: 'front:affil', group: 'front', status: probs.length ? 'bad' : 'ok',
          title: probs.length ? 'Nomor afiliasi penulis tidak cocok' : 'Nomor afiliasi penulis sesuai',
          detail: probs.join(' ') + (probs.length ? ' Penulis: ' + an.authors.map(function (a) { return a.nums.join(','); }).join(' · ') + '; afiliasi: ' + an.affils.map(function (a) { return a.nums.join(','); }).join(' · ') + '.' : ''),
          location: { story: 'body', index: anchor, text: body[anchor].text } });
      }
    }
    // Nama jurnal lain di header/footer (sisa templat jurnal lain).
    var names = journalNames(hft), ref = cite && cite.journal ? cleanJournal(cite.journal) : names[0];
    if (ref && names.length) {
      var foreign = names.filter(function (n) { return !sameJournal(n, ref); });
      var hfKey = Object.keys(model.headerFooter || {}).filter(function (k) { return (model.headerFooter[k] || []).some(function (p) { return foreign.some(function (f) { return p.text.indexOf(f.split(' ')[0]) >= 0; }); }); })[0];
      out.push({ id: 'front:journal', group: 'front', status: foreign.length ? 'bad' : 'ok',
        title: foreign.length ? 'Header/footer menyebut jurnal lain' : 'Nama jurnal di header/footer konsisten',
        detail: foreign.length ? 'Ditemukan "' + foreign.join('", "') + '", padahal naskah ini untuk "' + ref + '". Kemungkinan sisa templat jurnal lain — periksa juga ISSN dan alamat situsnya.' : '',
        location: foreign.length && hfKey ? { story: hfKey, text: foreign[0] } : null });
    }
    return out;
  }


  // ---------- ARTICLE HISTORY ----------
  // "Received: 30 August 2026 · Revised: … · Accepted: …" di halaman depan (badan, tabel, kotak
  // teks, atau header/footer halaman pertama). Diadaptasi dari pemeriksa word-template (TplCheck).
  var MONTHS = { jan: 1, january: 1, januari: 1, feb: 2, february: 2, februari: 2, peb: 2, mar: 3, march: 3, maret: 3, apr: 4, april: 4,
    may: 5, mei: 5, jun: 6, june: 6, juni: 6, jul: 7, july: 7, juli: 7, aug: 8, august: 8, agu: 8, agt: 8, agustus: 8, sep: 9, sept: 9,
    september: 9, oct: 10, october: 10, okt: 10, oktober: 10, nov: 11, november: 11, nop: 11, dec: 12, december: 12, des: 12, desember: 12 };
  var MONTH_ID = ['', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var DAY = 86400000;
  function monthOf(t) { var k = String(t).toLowerCase().replace(/\.$/, ''); return MONTHS[k] || (k.length >= 3 ? MONTHS[k.slice(0, 3)] : 0) || 0; }
  function dim(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function mkDate(y, m, d, raw, fmt) {
    if (!(m >= 1 && m <= 12) || !(d >= 1 && d <= dim(y, m))) return { invalid: true, raw: raw };
    return { y: y, m: m, d: d, t: Date.UTC(y, m - 1, d), raw: raw, fmt: fmt };
  }
  function parseDate(s) {
    var raw = clean(s), t = raw.replace(/(\d)(st|nd|rd|th)\b/gi, '$1').replace(/\.$/, ''), m;
    if ((m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(t))) return mkDate(+m[1], +m[2], +m[3], raw, 'ymd');
    if ((m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(t))) {
      var d = +m[1], mo = +m[2];
      if (mo > 12 && d <= 12) { var x = d; d = mo; mo = x; }
      return mkDate(+m[3], mo, d, raw, 'dmy-num');
    }
    var y = 0, mon = 0, day = 0;
    t.replace(/,/g, ' ').split(/\s+/).filter(Boolean).forEach(function (tok) {
      if (/^\d{4}$/.test(tok)) y = +tok; else if (/^\d{1,2}$/.test(tok)) day = +tok; else if (monthOf(tok)) mon = monthOf(tok);
    });
    if (y && mon && day) return mkDate(y, mon, day, raw, 'name');
    return null;
  }
  function fmtDate(x) { return x && x.t != null ? x.d + ' ' + MONTH_ID[x.m] + ' ' + x.y : '—'; }
  function addMonths(x, n) { var t = new Date(Date.UTC(x.y, x.m - 1 + n, 1)), y = t.getUTCFullYear(), m = t.getUTCMonth() + 1; return Date.UTC(y, m - 1, Math.min(x.d, dim(y, m))); }
  var HIST_KEYS = [['received', /^(received|submitted|diterima|dikirim|tanggal\s+masuk|naskah\s+masuk)$/i], ['revised', /^(revised|revision|revisi|direvisi|diperbaiki|accepted\s+after\s+revision)$/i],
    ['accepted', /^(accepted|disetujui|diterima\s+untuk\s+diterbitkan)$/i], ['published', /^(published|available\s+online|diterbitkan|terbit|online)$/i]];
  var HIST_LABEL = { received: 'Received', revised: 'Revised', accepted: 'Accepted', published: 'Published' };
  var DATE_PLACEHOLDER = /\b(x{2,}|d{2}|mm|yyyy|tt|bb|month|bulan|date)\b|x{2}[-/.]x{2}/i;

  function historyLines(model, body, stop) {
    var out = [];
    for (var i = 0; i < Math.min(body.length, stop); i++) out.push({ story: 'body', index: i, text: body[i].text });
    (model.textboxes || []).forEach(function (p) { out.push({ story: 'textbox', text: p.text }); });
    var hf = model.headerFooter || {};
    [model.firstPageHeader, model.firstPageFooter].forEach(function (k) { (hf[k] || []).forEach(function (p) { out.push({ story: k, text: p.text }); }); });
    return out;
  }
  function extractHistory(lines) {
    var out = {}, label = null;
    lines.forEach(function (ln) {
      if (/^\s*(article\s+history|riwayat\s+artikel|history)\s*:?\s*$/i.test(ln.text)) label = ln;
      // Beberapa label dalam satu baris ("Article History Received: … Revised: … Accepted: …"):
      // dipisah sebelum setiap label yang diikuti titik dua.
      var oneLine = String(ln.text).replace(/\s+(?=(?:received|submitted|revised|revision|accepted|published|available\s+online|diterima|direvisi|revisi|disetujui|diterbitkan)\s*(?:date|tanggal|on)?\s*[:：])/gi, '\n');
      if (oneLine !== String(ln.text) && /^\s*(article\s+history|riwayat\s+artikel)\b/i.test(ln.text)) label = label || ln;
      oneLine.split(/[;|\n\u000b]/).forEach(function (part0) {
        var part = clean(part0).replace(/^[(\[]+/, '').replace(/[)\]]+$/, '');
        var m = /^\s*([A-Za-z][A-Za-z ]{2,30}?)\s*(?:date|tanggal|on)?\s*[:：]\s*(.+?)\s*$/i.exec(part);
        if (!m) return;
        var key = HIST_KEYS.filter(function (k) { return k[1].test(m[1].trim()); })[0];
        if (key && !out[key[0]]) out[key[0]] = { text: m[2], date: parseDate(m[2]), loc: ln, placeholder: DATE_PLACEHOLDER.test(m[2]) };
      });
    });
    return { items: out, label: label };
  }
  function histLoc(h) {
    if (!h || !h.loc) return null;
    return h.loc.story === 'body' ? { story: 'body', index: h.loc.index, text: h.loc.text } : h.loc.story === 'textbox' ? null : { story: h.loc.story, text: h.text };
  }
  function issueInfo(model) {
    var hf = model.headerFooter || {}, keys = [model.firstPageHeader, 'header:first', 'header:default', 'header:even', model.firstPageFooter];
    for (var i = 0; i < keys.length; i++) {
      var ps = hf[keys[i]] || [];
      for (var j = 0; j < ps.length; j++) {
        var m = /Vol(?:ume)?\.?\s*(\d+)\s*[,;]?\s*(?:No|Issue|Iss|Nomor|Number)\.?\s*(\d+)\s*[,;]?\s*\(?\s*(?:([A-Za-z]+)\.?\s+)?(\d{4})?\s*\)?/i.exec(clean(ps[j].text));
        if (m) return { volume: m[1], issue: m[2], month: m[3] ? monthOf(m[3]) : 0, monthText: m[3] || '', year: m[4] || '', story: keys[i] };
      }
    }
    return null;
  }
  function historyChecks(model, body, stop, cite, rules, today) {
    var out = [], H = extractHistory(historyLines(model, body, stop)), I = H.items;
    var hr = Object.assign(defaultRules().history, rules.history || {});
    var any = I.received || I.revised || I.accepted;
    if (!any) {
      out.push({ id: 'hist:none', group: 'history', status: H.label ? 'bad' : 'info', title: H.label ? 'Isi Article History tidak terbaca' : 'Article history tidak ditemukan',
        detail: H.label ? 'Ada judul "Article History", tetapi baris Received/Revised/Accepted tidak terbaca. Tulis dengan pola "Received: 30 August 2026".' : 'Tidak ada baris Received/Revised/Accepted di halaman depan. Abaikan bila template jurnal ini tidak memakainya.',
        location: H.label ? histLoc({ loc: H.label, text: H.label.text }) : null });
      return out;
    }
    var placeholders = [];
    ['received', 'revised', 'accepted'].forEach(function (k) {
      var h = I[k];
      if (!h) { if (k !== 'revised' || hr.requireRevised !== false) out.push({ id: 'hist:missing:' + k, group: 'history', status: k === 'revised' ? 'warn' : 'bad', title: HIST_LABEL[k] + ' tidak ditemukan', detail: 'Tambahkan baris "' + HIST_LABEL[k] + ': tanggal" di Article History.', location: histLoc(I.received || I.accepted || I.revised) }); return; }
      if (h.placeholder && (!h.date || h.date.invalid)) { placeholders.push(h); return; }
      if (!h.date) out.push({ id: 'hist:read:' + k, group: 'history', status: 'bad', title: 'Tanggal ' + HIST_LABEL[k] + ' tidak terbaca', detail: 'Tertulis "' + h.text + '". Gunakan pola seperti "30 August 2026" atau "2026-08-30".', location: histLoc(h) });
      else if (h.date.invalid) out.push({ id: 'hist:read:' + k, group: 'history', status: 'bad', title: 'Tanggal ' + HIST_LABEL[k] + ' tidak valid', detail: 'Tertulis "' + h.text + '" — tanggal itu tidak ada di kalender.', location: histLoc(h) });
    });
    if (placeholders.length) out.push({ id: 'hist:placeholder', group: 'history', status: 'bad', title: 'Article history masih berisi isian templat',
      detail: placeholders.map(function (h) { return HIST_LABEL[Object.keys(I).filter(function (k) { return I[k] === h; })[0]] + ': "' + h.text + '"'; }).join(' · ') + '. Isi tanggal sebenarnya.', location: histLoc(placeholders[0]) });
    function good(x) { return x && x.date && !x.date.invalid && x.date.t != null; }
    var R = good(I.received) ? I.received.date : null, V = good(I.revised) ? I.revised.date : null, A = good(I.accepted) ? I.accepted.date : null;
    var P = good(I.published) ? I.published.date : null;
    function asDate(t) { var x = new Date(t); return { y: x.getUTCFullYear(), m: x.getUTCMonth() + 1, d: x.getUTCDate(), t: t }; }
    function months(n) { return String(n).replace('.', ',') + ' bulan'; }
    function rangeText(lo, hi, unit) { return lo != null && hi != null ? lo + '–' + hi + ' ' + unit : lo != null ? 'minimal ' + lo + ' ' + unit : 'maksimal ' + hi + ' ' + unit; }
    // Jarak antartanggal Article history. Batas bulan dihitung per kalender (30 Agustus + 3 bulan = 30 November),
    // batas hari dihitung per hari. Batas yang kosong (null/0) tidak dicek.
    function gapCheck(id, fromLabel, toLabel, F, T, loc, lo, hi, unit) {
      var days = Math.round((T.t - F.t) / DAY);
      var det = fmtDate(F) + ' → ' + fmtDate(T) + ' = ' + days + ' hari' + (unit === 'bulan' ? ' (±' + (days / 30.44).toFixed(1).replace('.', ',') + ' bulan)' : '') + '.';
      lo = lo || null; hi = hi || null;
      if (T.t < F.t) { out.push({ id: id, group: 'history', status: 'bad', title: toLabel + ' lebih awal dari ' + fromLabel, detail: det, location: loc }); return; }
      if (lo == null && hi == null) { out.push({ id: id, group: 'history', status: 'info', title: fromLabel + ' → ' + toLabel + ' ' + days + ' hari', detail: det, location: loc }); return; }
      var loT = lo == null ? null : unit === 'bulan' ? addMonths(F, lo) : F.t + lo * DAY;
      var hiT = hi == null ? null : unit === 'bulan' ? addMonths(F, hi) : F.t + hi * DAY;
      var rule = 'Aturan: ' + rangeText(lo, hi, unit) + '.';
      if (loT != null && T.t < loT) out.push({ id: id, group: 'history', status: 'bad', title: fromLabel + ' → ' + toLabel + ' kurang dari ' + (unit === 'bulan' ? months(lo) : lo + ' hari'),
        detail: det + ' ' + rule + ' ' + toLabel + ' paling cepat ' + fmtDate(asDate(loT)) + ' — kurang ' + Math.round((loT - T.t) / DAY) + ' hari.', location: loc });
      else if (hiT != null && T.t > hiT) out.push({ id: id, group: 'history', status: 'bad', title: fromLabel + ' → ' + toLabel + ' lebih dari ' + (unit === 'bulan' ? months(hi) : hi + ' hari'),
        detail: det + ' ' + rule + ' ' + toLabel + ' paling lambat ' + fmtDate(asDate(hiT)) + ' — lebih ' + Math.round((T.t - hiT) / DAY) + ' hari.', location: loc });
      else out.push({ id: id, group: 'history', status: 'ok', title: fromLabel + ' → ' + toLabel + ' ' + days + ' hari (' + rangeText(lo, hi, unit) + ')', detail: det, location: loc });
    }
    if (R && A) gapCheck('hist:gap', 'Received', 'Accepted', R, A, histLoc(I.accepted), hr.minMonths, hr.maxMonths, 'bulan');
    if (V) {
      var vp = [];
      if (R && V.t < R.t) vp.push('Revised (' + fmtDate(V) + ') lebih awal dari Received (' + fmtDate(R) + ').');
      if (A && V.t > A.t) vp.push('Revised (' + fmtDate(V) + ') setelah Accepted (' + fmtDate(A) + ').');
      if (vp.length) out.push({ id: 'hist:order', group: 'history', status: 'bad', title: 'Urutan tanggal Revised tidak masuk akal', detail: vp.join(' '), location: histLoc(I.revised) });
      else {
        if (R) gapCheck('hist:gap:rev', 'Received', 'Revised', R, V, histLoc(I.revised), hr.revisedMinMonths, hr.revisedMaxMonths, 'bulan');
        if (A) gapCheck('hist:gap:acc', 'Revised', 'Accepted', V, A, histLoc(I.accepted), hr.revToAccMinDays, hr.revToAccMaxDays, 'hari');
      }
    }
    if (A && P) gapCheck('hist:gap:pub', 'Accepted', 'Published', A, P, histLoc(I.published), hr.accToPubMinDays, hr.accToPubMaxDays, 'hari');
    else if (A && I.published && !P) out.push({ id: 'hist:read:published', group: 'history', status: 'bad', title: 'Tanggal Published tidak terbaca', detail: 'Tertulis "' + I.published.text + '". Gunakan pola seperti "30 August 2026" atau "2026-08-30".', location: histLoc(I.published) });
    // Tanggal akses sumber (accessed/retrieved/diakses) setelah Accepted: naskah diubah atau
    // rujukannya ditambah sesudah diterima — atau tanggalnya salah ketik.
    if (A) {
      var late = [], seenAcc = {};
      body.forEach(function (p, i) {
        var re = /\b(?:accessed|retrieved|diakses)(?:\s+(?:on|pada))?\s*:?\s+((?:\d{1,2}\s+)?[A-Za-z]+\.?\s+(?:\d{1,2},?\s+)?\d{4})/gi, mm;
        while ((mm = re.exec(String(p.text || '')))) {
          var dd = parseDate(mm[1]);
          if (!dd || dd.invalid || dd.t == null || dd.t <= A.t || seenAcc[mm[1]]) continue;
          seenAcc[mm[1]] = 1; late.push({ text: mm[1], date: dd, index: i, para: p.text });
        }
      });
      if (late.length) out.push({ id: 'hist:access-after', group: 'history', status: 'warn', title: 'Tanggal akses sumber setelah Accepted',
        detail: late.slice(0, 4).map(function (x) { return fmtDate(x.date); }).join(', ') + (late.length > 4 ? ' (+' + (late.length - 4) + ')' : '') + ' — sesudah Accepted ' + fmtDate(A) + '. Bila naskah memang diperbarui sesudah diterima, sesuaikan Article History; bila bukan, periksa tanggal aksesnya.',
        location: { story: 'body', index: late[0].index, text: late[0].para } });
    }
    var issue = issueInfo(model);
    if (A && issue && issue.year) {
      var endT = Date.UTC(+issue.year, issue.month || 12, 0);
      if (A.t > endT) out.push({ id: 'hist:issue', group: 'history', status: 'warn', title: 'Accepted setelah bulan terbit', detail: 'Accepted ' + fmtDate(A) + ', padahal terbitan ' + (issue.monthText && issue.month ? issue.monthText + ' ' : '') + issue.year + '.', location: histLoc(I.accepted) });
    }
    var todayT = Date.UTC(today.getFullYear(), today.getMonth(), today.getDate());
    var fut = [['received', R], ['revised', V], ['accepted', A]].filter(function (x) { return x[1] && x[1].t > todayT; });
    if (fut.length) out.push({ id: 'hist:future', group: 'history', status: 'info', title: 'Tanggal di masa depan', detail: fut.map(function (x) { return HIST_LABEL[x[0]] + ' ' + fmtDate(x[1]); }).join(', ') + ' — lewat dari hari ini. Periksa kembali bila bukan jadwal yang disengaja.', location: histLoc(I[fut[0][0]]) });
    var fmts = [R, V, A, P].filter(Boolean).map(function (x) { return x.fmt; });
    if (fmts.filter(function (f, i, a) { return a.indexOf(f) === i; }).length > 1) out.push({ id: 'hist:format', group: 'history', status: 'warn', title: 'Format tanggal tidak seragam',
      detail: ['received', 'revised', 'accepted', 'published'].filter(function (k) { return I[k] && (k !== 'published' || P); }).map(function (k) { return HIST_LABEL[k] + ': ' + I[k].text; }).join(' · ') + '.', location: histLoc(I.received) });
    if (cite && cite.year && A && String(A.y) !== cite.year && !(issue && issue.year === cite.year)) out.push({ id: 'hist:year', group: 'history', status: 'warn', title: 'Tahun Accepted berbeda dengan tahun di How to cite', detail: 'Accepted ' + A.y + ', How to cite ' + cite.year + '.', location: histLoc(I.accepted) });
    return out;
  }

  // ---------- HEADER & FOOTER ----------
  // Isian templat ("Author", "Title…", XXXX, "Month 2026", DOI "xxx"), running head penulis
  // ("Wu et al."), running title (awal judul + "…"), dan "Page 57–71" vs penomoran dokumen.
  var HF_WHERE = { first: 'halaman pertama', default: 'halaman ganjil/semua', even: 'halaman genap' };
  function hfWhere(k) { var m = /^(header|footer):(\w+)$/.exec(k) || []; return (m[1] === 'footer' ? 'Footer' : 'Header') + ' ' + (HF_WHERE[m[2]] || ''); }
  function hfLines(model) {
    var hf = model.headerFooter || {}, out = [];
    Object.keys(hf).forEach(function (k) { (hf[k] || []).forEach(function (p) { String(p.text).split(/[\n\u000b]/).forEach(function (t) { if (clean(t)) out.push({ story: k, text: t, ct: clean(t) }); }); }); });
    return out;
  }
  function initialsOfName(tokens) { return tokens.filter(function (w) { return !PARTICLES.test(w); }).map(function (w) { return w.split('-').map(function (x) { return x.charAt(0).toUpperCase(); }).join(''); }).join(''); }
  var PARTICLES = /^(bin|binti|binte|van|von|de|der|den|da|di|du|del|la|le|al|el|ibn|a\/l|a\/p)$/i;
  function hfChecks(model, title, cite, pageInfo, byline) {
    var out = [], lines = hfLines(model);
    if (!lines.length) return out;
    var seen = {};
    function once(key) { if (seen[key]) return false; seen[key] = true; return true; }
    var authors = cite ? citationAuthors(cite.authorsText) : null;
    var first = authors && authors[0] ? authors[0].surname : byline && byline[0] ? byline[0].tokens[byline[0].tokens.length - 1] : null;
    var nAuth = authors ? authors.length : byline ? byline.length : 0;
    var ph = [];
    lines.forEach(function (ln) {
      var t = ln.ct;
      if (HTC_RE.test(t) || /correspond|e-?mail|@/i.test(t)) return;
      var found = [];
      if (/(^|[\s|│])(author|authors|penulis|nama\s+penulis|first\s+author)(\s*(et\s+al\.?)?)(?=\s*[│|\t]|\s*$)/i.test(t)) found.push('"Author"');
      if (/(^|[\s|│])(title|judul|article\s+title|short\s+title|running\s+title)\s*(…|\.{2,})?\.*(?=\s*$|\s*[│|])/i.test(t)) found.push('"Title…"');
      var xm = t.match(/[A-Z\-]*ISSN[^;|]*?[XY]{4}[^;|]*/i) || t.match(/\S*[XY]{4}\S*/);
      if (xm) found.push('"' + clean(xm[0]) + '"');
      if (/\bVol\.?\s*X\b|\bNo\.?\s*X\b/i.test(t)) found.push('"Vol./No. X"');
      if (/\b(month|bulan)\s*,?\s*\d{4}\b/i.test(t)) found.push('"' + (/\b(month|bulan)\s*,?\s*\d{4}/i.exec(t)[0]) + '"');
      if (/doi[^\s]*\s*\S*x{3}/i.test(t)) found.push('DOI "' + (/\S*x{3}\S*/i.exec(t) || [''])[0] + '"');
      if (found.length && once('ph|' + t)) ph.push({ story: ln.story, text: t, found: found });
    });
    if (ph.length) out.push({ id: 'hf:placeholder', group: 'hf', status: 'bad', title: 'Isian templat di header/footer belum diganti',
      detail: ph.map(function (x) { return hfWhere(x.story) + ': ' + x.found.join(', '); }).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(' · ') + '.', location: { story: ph[0].story, text: ph[0].text } });

    // running head penulis
    var rhDone = false;
    lines.forEach(function (ln) {
      if (rhDone || !first) return;
      var t = ln.ct;
      if (HTC_RE.test(t)) return;
      var m = /^(?:.*?\b)?([\p{Lu}][\p{L}'’\-]+(?:\s[\p{Lu}][\p{L}'’\-]+)?)(\.?)(?:,\s*(?:\p{Lu}\.\s*)+)?\s*,?\s+et\s+al\.?/u.exec(t) ||
        /^([\p{Lu}][\p{L}'’\-]+)(\.?)\s*(?:&|and|dan)\s*[\p{Lu}][\p{L}'’\-]+(?=\s*[│|\t])/u.exec(t);
      if (!m) return;
      rhDone = true;
      var written = clean(m[0]), sn = m[1];
      var want = nAuth === 1 ? first : nAuth === 2 && authors && authors[1] ? first + ' & ' + authors[1].surname : first + ' et al.';
      var probs = [];
      if (fold(sn).toLowerCase() !== fold(first).toLowerCase() && fold(sn).toLowerCase().slice(-fold(first).length) !== fold(first).toLowerCase()) probs.push('penulis pertama adalah ' + first);
      if (m[2] === '.' || /\.\s*,\s*et\s+al/i.test(written)) probs.push('ada titik/koma berlebih setelah nama');
      if (nAuth && nAuth < 3 && /et\s+al/i.test(written)) probs.push('naskah ini ' + nAuth + ' penulis, jadi tidak memakai "et al."');
      var stories = Object.keys(model.headerFooter || {}).filter(function (k) { return (model.headerFooter[k] || []).some(function (p) { return p.text.indexOf(m[0].trim()) >= 0; }); });
      out.push({ id: 'hf:runhead', group: 'hf', status: probs.length ? 'bad' : 'ok', title: probs.length ? 'Running head penulis perlu diperbaiki' : 'Running head penulis sesuai (' + written + ')',
        detail: probs.length ? 'Tertulis "' + written + '", seharusnya "' + want + '" — ' + probs.join('; ') + '.' : '', location: { story: ln.story, text: m[0].trim() },
        fix: probs.length && stories.length ? { stories: stories, story: stories[0], find: m[0].trim(), replace: want, label: 'Ubah jadi ' + want } : null });
    });

    // running title
    var rtDone = false;
    if (title) lines.forEach(function (ln) {
      if (rtDone) return;
      var t = ln.ct, m = /[│|]\s*(.+?)\s*$/.exec(t);
      if (!m || HTC_RE.test(t) || /\d+\s*$/.test(m[1]) && clean(m[1]).split(' ').length < 2 || /journal|jurnal|issn/i.test(m[1])) return;
      // Nama jurnal di header/footer bukan running title.
      if (cite && cite.journal && sameJournal(clean(m[1]).replace(/[.,\s]+$/, ''), cleanJournal(cite.journal))) return;
      var rt = m[1].replace(/\s*(…|\.{2,})\.?\s*$/, ''), ell = /(…|\.{2,})\.?\s*$/.test(m[1]);
      var short = words(rt), full = words(title.text);
      if (short.length < 2) return;
      rtDone = true;
      var prefix = short.every(function (w, k) { return full[k] === w; });
      var inTitle = short.every(function (w) { return full.indexOf(w) >= 0 || acronymIn(w, full); });
      var st = prefix || !ell && inTitle ? 'ok' : 'bad';
      out.push({ id: 'hf:runtitle', group: 'hf', status: st, title: st === 'ok' ? 'Running title sesuai judul' : 'Running title tidak sama dengan judul',
        detail: st === 'ok' ? '"' + clean(m[1]) + '"' + (prefix ? '' : ' — judul singkat dari kata-kata judul.') : 'Tertulis "' + clean(m[1]) + '", judul naskah "' + clean(title.text).slice(0, 90) + (title.text.length > 90 ? '…' : '') + '". ' + (ell ? 'Running title berakhiran "…" harus berupa awal judul.' : 'Kata-katanya tidak diambil dari judul.'),
        location: { story: ln.story, text: m[1] } });
    });

    // rentang halaman di header/footer ("Page 57–71", "pp. 57-71")
    for (var i = 0; i < lines.length; i++) {
      var pm = /\b(?:Page|Pages|pp?\.|Hal(?:aman)?\.?)\s*(\d+)\s*[-–—]\s*(\d+)/i.exec(lines[i].ct);
      if (!pm) continue;
      var a = +pm[1], b = +pm[2], pp = [];
      if (b < a) pp.push('rentangnya terbalik');
      if (pageInfo && pageInfo.startSet && a !== pageInfo.start) pp.push('penomoran dokumen dimulai dari ' + pageInfo.start);
      if (pageInfo && pageInfo.count && b !== pageInfo.end && a === pageInfo.start) pp.push('dokumen berakhir di halaman ' + pageInfo.end);
      if (cite && cite.pageStart && /^\d+$/.test(cite.pageStart) && (+cite.pageStart !== a || cite.pageEnd && +cite.pageEnd !== b)) pp.push('How to cite menulis ' + cite.pageStart + '–' + cite.pageEnd);
      out.push({ id: 'hf:pages', group: 'hf', status: pp.length ? 'bad' : 'ok', title: pp.length ? hfWhere(lines[i].story) + ' menulis ' + clean(pm[0]) + ' — tidak sesuai' : 'Rentang halaman di header/footer sesuai (' + clean(pm[0]) + ')',
        detail: pp.length ? pp.join('; ') + '.' : '', location: { story: lines[i].story, text: pm[0] } });
      break;
    }
    return out;
  }
  function levenshtein(a, b) {
    var d = []; for (var i = 0; i <= a.length; i++) d[i] = [i];
    for (var j = 1; j <= b.length; j++) d[0][j] = j;
    for (i = 1; i <= a.length; i++) for (j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    return d[a.length][b.length];
  }
  function acronymIn(w, full) {
    if (w.length < 2 || w.length > 6) return false;
    for (var i = 0; i + w.length <= full.length; i++) {
      var ok = true;
      for (var k = 0; k < w.length; k++) if (full[i + k].charAt(0) !== w.charAt(k)) { ok = false; break; }
      if (ok) return true;
    }
    return false;
  }

  // ---------- TANDA BACA HOW TO CITE ----------
  function punctuationCheck(htc, cite) {
    var raw = clean(htc.text), noUrl = raw.replace(/https?:\/\/\S+/g, ' ').replace(/\b10\.\d{4,9}\/\S+/g, ' ');
    var p = [], m;
    if ((m = /(\S{0,14}[^.\s]\.\.)(?!\.)/.exec(noUrl))) p.push('titik ganda di "' + m[1] + '"');
    if ((m = /(\S{0,12})\s+([,.;:])(?=\s|$)/.exec(noUrl)) && !/\b(pp|p|vol|no)$/i.test(m[1])) p.push('spasi sebelum tanda baca "' + m[2] + '" (setelah "' + m[1] + '")');
    var ds = String(htc.text).replace(/^\s+|\s+$/g, ''), dre = /(.{0,14}\S)[ \u00a0]{2,}(?=\S)/g, dm, dctx = [];
    while ((dm = dre.exec(ds)) && dctx.length < 3) dctx.push('"' + dm[1] + '"');
    if (dctx.length) p.push('spasi ganda setelah ' + dctx.join(', '));
    if ((m = /(\S{0,10},)(?=[\p{L}])/u.exec(noUrl))) p.push('tidak ada spasi setelah koma di "' + m[1] + '"');
    var authors = cite && cite.authorsText ? cite.authorsText : '';
    var list = citationAuthors(authors);
    if (list && list.length >= 2 && !/&/.test(authors) && !/et\s+al/i.test(authors)) p.push('tidak ada "&" sebelum penulis terakhir (APA 7)');
    if (list && list.length >= 2 && /&/.test(authors) && !/,\s*&/.test(authors)) p.push('APA 7 memakai koma sebelum "&" ("…, & Nama, I.")');
    return p;
  }

  // ---------- HOW TO CITE ----------
  var HTC_RE = /(how\s+to\s+cite(?:\s+this\s+(?:article|paper))?|to\s+cite\s+this\s+(?:article|paper)|cite\s+this\s+(?:article|paper)(?:\s+as)?|cara\s+(?:mengutip|menyitasi|sitasi)(?:\s+artikel\s+ini)?|sitasi\s+artikel\s+ini)\s*:?\s*/i;
  var DASH_CLASS = '\\-\\u2010\\u2011\\u2012\\u2013\\u2014\\u2212';

  function findHowToCite(model) {
    var stories = [];
    if (model.headerFooter) {
      [model.firstPageFooter, model.firstPageHeader, 'footer:default', 'header:default', 'footer:first', 'header:first', 'footer:even', 'header:even'].forEach(function (k) {
        if (model.headerFooter[k] && stories.every(function (s) { return s.story !== k; })) stories.push({ story: k, paras: model.headerFooter[k] });
      });
    }
    stories.unshift({ story: 'body', paras: model.body });
    if (model.textboxes && model.textboxes.length) stories.push({ story: 'textbox', paras: model.textboxes });
    for (var s = 0; s < stories.length; s++) {
      var ps = stories[s].paras;
      for (var i = 0; i < ps.length; i++) {
        var m = HTC_RE.exec(ps[i].text);
        if (!m) continue;
        var start = m.index + m[0].length, text = ps[i].text.slice(start), extra = [];
        for (var j = i + 1; j < ps.length && clean(text).length < 40; j++) { if (clean(ps[j].text)) { text += ' ' + ps[j].text; extra.push(j); } }
        return { story: stories[s].story, index: i, offset: start, label: clean(m[0]), text: text, paraText: ps[i].text, more: extra };
      }
    }
    return null;
  }

  function parseCitation(text, manuscriptTitle, journalHint) {
    var t = String(text || '').replace(/[\s ]+/g, ' ').trim();
    var out = { raw: t };
    var ym = /\((\d{4})[a-z]?(?:,[^)]*)?\)\s*\.?\s*/.exec(t);
    if (!ym) return out;
    out.year = ym[1];
    out.authorsText = t.slice(0, ym.index).trim();
    var rest = t.slice(ym.index + ym[0].length);
    var doi = /\b(10\.\d{4,9}\/[^\s"<>]+)/.exec(rest);
    if (doi) { out.doi = doi[1].replace(/[.,;]+$/, ''); out.doiPrefix = clean(rest.slice(0, doi.index).replace(/^[\s\S]*?(?=(doi|https?:)[^\s]*\s*$)/i, '')); }
    var volRe = new RegExp(',\\s*(\\d+)\\s*(?:\\(\\s*([^)]+?)\\s*\\))?\\s*,\\s*(?:pp?\\.\\s*)?([A-Za-z]?\\d+)\\s*([' + DASH_CLASS + ']+)\\s*([A-Za-z]?\\d+)');
    var vm = volRe.exec(rest), cut;
    if (vm) {
      out.volume = vm[1]; out.issue = vm[2] || null; out.pageStart = vm[3]; out.pageDash = vm[4]; out.pageEnd = vm[5];
      out.pagesText = rest.substr(vm.index, vm[0].length).replace(/^,\s*\d+\s*(?:\([^)]*\))?\s*,\s*/, '');
      out.pagesTextFull = vm[3] + vm[4] + vm[5];
      cut = vm.index;
    } else {
      var art = /,\s*(\d+)\s*(?:\(\s*([^)]+?)\s*\))?\s*,\s*(?:article\s+|art\.\s*|e)?([A-Za-z]?\d+)\s*\.(?!\d)/i.exec(rest);
      var pp = /\bpp?\.\s*([A-Za-z]?\d+)\s*([\-‐-—−]+)\s*([A-Za-z]?\d+)/.exec(rest);
      if (pp) { out.pageStart = pp[1]; out.pageDash = pp[2]; out.pageEnd = pp[3]; out.pagesTextFull = pp[1] + pp[2] + pp[3]; cut = rest.lastIndexOf(',', pp.index); }
      else if (art) { out.volume = art[1]; out.issue = art[2] || null; out.articleNumber = art[3]; cut = art.index; }
    }
    var pre = (cut != null && cut >= 0 ? rest.slice(0, cut) : rest).trim();
    // Judul vs nama jurnal: titik potong di setiap ". " / "? " / "! "; dipilih yang judulnya paling
    // mirip judul naskah (atau yang nama jurnalnya cocok dengan header), bukan potongan pertama.
    var splits = [], re = /([.?!])\s+/g, sm;
    while ((sm = re.exec(pre))) splits.push({ at: sm.index, keep: sm[1] === '?' || sm[1] === '!' ? 1 : 0, next: sm.index + sm[0].length });
    var best = null;
    splits.forEach(function (sp) {
      var title = pre.slice(0, sp.at + sp.keep).trim(), journal = pre.slice(sp.next).replace(/[,\s]+$/, '').trim();
      if (!title || !journal) return;
      var score = 0;
      if (manuscriptTitle) score += similarity(title, manuscriptTitle) * 2;
      if (journalHint) score += similarity(journal, journalHint);
      if (!manuscriptTitle && !journalHint) score = sp.at; // tanpa petunjuk: potongan terakhir
      if (!best || score > best.score) best = { score: score, title: title, journal: journal, offset: 0 };
    });
    if (best) {
      out.title = best.title; out.journal = best.journal;
      var titleAt = t.indexOf(best.title, ym.index);
      out.titleOffset = titleAt;
    } else if (pre) out.title = pre.replace(/[.\s]+$/, '');
    return out;
  }

  // Dice dua-gram kata, 0..1
  function similarity(a, b) {
    var x = words(a), y = words(b);
    if (!x.length || !y.length) return 0;
    var bag = {}, hit = 0;
    x.forEach(function (w) { bag[w] = (bag[w] || 0) + 1; });
    y.forEach(function (w) { if (bag[w]) { bag[w]--; hit++; } });
    return 2 * hit / (x.length + y.length);
  }

  // Perbedaan kata (LCS) untuk ditampilkan: [{op:'eq'|'del'|'ins', text}]
  function diffWords(a, b) {
    var A = clean(a).split(' '), B = clean(b).split(' ');
    function k(w) { return fold(w).toLowerCase().replace(/[^\p{L}\p{N}'-]/gu, ''); }
    var n = A.length, m = B.length, dp = [];
    for (var i = 0; i <= n; i++) { dp.push(new Array(m + 1).fill(0)); }
    for (i = n - 1; i >= 0; i--) for (var j = m - 1; j >= 0; j--) dp[i][j] = k(A[i]) === k(B[j]) ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    var out = []; i = 0; j = 0;
    function push(op, w) { var l = out[out.length - 1]; if (l && l.op === op) l.text += ' ' + w; else out.push({ op: op, text: w }); }
    while (i < n && j < m) {
      if (k(A[i]) === k(B[j])) { push('eq', B[j]); i++; j++; }
      else if (dp[i + 1][j] >= dp[i][j + 1]) push('del', A[i++]);
      else push('ins', B[j++]);
    }
    while (i < n) push('del', A[i++]);
    while (j < m) push('ins', B[j++]);
    return out;
  }

  // Title Case: sebagian besar kata isi (selain kata pertama & sesudah titik dua) berhuruf kapital.
  var MINOR = /^(a|an|the|and|or|but|nor|for|of|in|on|at|to|by|with|from|as|via|vs|per|into|over|than|yang|dan|di|ke|dari|untuk|pada|dengan|dalam)$/i;
  function titleCaseRatio(t) {
    var toks = clean(t).split(' '), caps = 0, total = 0;
    toks.forEach(function (w, i) {
      var prev = toks[i - 1] || '';
      if (i === 0 || /[:?!]$/.test(prev)) return;
      var core = w.replace(/^[^\p{L}]+/u, '');
      if (!core || MINOR.test(core.replace(/[^\p{L}]/gu, '')) || /^\p{Lu}{2,}/u.test(core)) return;
      total++;
      if (/^\p{Lu}/u.test(core)) caps++;
    });
    return total ? caps / total : 0;
  }

  function citationAuthors(text) {
    var s = String(text || '').replace(/\s*(?:&|\band\b|\bdan\b)\s*/g, ', ').replace(/\s+/g, ' ').trim().replace(/[.,\s]+$/, '.');
    var toks = s.split(/\s*,\s*/).filter(Boolean), out = [];
    for (var i = 0; i < toks.length; i++) {
      var surname = toks[i].trim(), init = (toks[i + 1] || '').trim();
      if (/^(?:\p{Lu}\.?[\s-]*){1,4}\.?$/u.test(init) && !/^(?:\p{Lu}\.?[\s-]*){1,4}\.?$/u.test(surname)) { out.push({ surname: surname, initials: init.replace(/[^\p{Lu}]/gu, '') }); i++; }
      else if (/^\.\.\.|…/.test(surname)) continue;
      else return null; // bukan pola "Nama, I." → tidak dibandingkan
    }
    return out;
  }

  function hfText(model) {
    var hf = model.headerFooter || {};
    return Object.keys(hf).map(function (k) { return (hf[k] || []).map(function (p) { return p.text; }).join('\n'); }).join('\n');
  }

  // ---------- ATURAN ----------
  function defaultRules() {
    return {
      title: { min: null, max: 20 },
      abstract: { min: 150, max: 250 },
      introduction: { min: null, max: null },
      method: { min: null, max: null },
      results_discussion: { min: null, max: null },
      conclusion: { min: null, max: null },
      total: { min: null, max: null },
      keywords: { min: 3, max: 6 },
      // Article history: Received → Accepted minimal 3 bulan (boleh lebih), Received → Revised 2 bulan,
      // Revised → Accepted 2–3 minggu, Accepted → Published 10–14 hari. Kosong = tidak dicek.
      history: { minMonths: 3, maxMonths: null, revisedMinMonths: 2, revisedMaxMonths: null, revToAccMinDays: 14, revToAccMaxDays: 21,
        accToPubMinDays: 10, accToPubMaxDays: 14, requireRevised: true },
      countTables: true, totalIncludesNotes: true
    };
  }
  function within(n, r) {
    if (!r || (r.min == null && r.max == null)) return 'info';
    if (r.min != null && n < r.min) return 'low';
    if (r.max != null && n > r.max) return 'high';
    return 'ok';
  }
  function limitText(r) {
    if (!r || (r.min == null && r.max == null)) return '';
    if (r.min != null && r.max != null) return r.min + '–' + r.max;
    return r.min != null ? '≥ ' + r.min : '≤ ' + r.max;
  }

  // ---------- ANALISIS ----------
  // opts: { rules, pages: { count, source: 'layout'|'file'|'estimate' } }
  function analyze(model, opts) {
    var o = opts || {}, rules = Object.assign(defaultRules(), o.rules || {});
    var body = model.body || [];
    var checks = [];
    function add(c) { checks.push(c); return c; }

    var heads = detectHeadings(body);
    var firstHead = heads.length ? heads[0].index : body.length;
    var sections = sectionStats(body, heads, rules);
    function sec(key) { return sections.filter(function (s) { return s.key === key; })[0] || null; }

    // ----- jumlah kata -----
    var abs = findAbstract(body, firstHead);
    var absIndex = abs ? abs.heading.index : firstHead;
    var title = findTitle(body, Math.min(absIndex, firstHead));
    var counts = [];
    function countRow(key, label, n, loc, extra) {
      var r = rules[key], st = within(n, r);
      counts.push(Object.assign({ key: key, label: label, words: n, limit: limitText(r), state: st, location: loc }, extra || {}));
    }
    if (title) countRow('title', 'Judul', countWords(body[title.index].countText), { story: 'body', index: title.index, text: title.text });
    else counts.push({ key: 'title', label: 'Judul', words: null, limit: limitText(rules.title), state: 'missing' });
    if (abs) countRow('abstract', 'Abstract', abs.words, { story: 'body', index: abs.heading.index, text: abs.heading.text }, { parts: abs.parts.length });
    else counts.push({ key: 'abstract', label: 'Abstract', words: null, limit: limitText(rules.abstract), state: 'missing' });
    [['introduction', 'Introduction'], ['method', 'Method'], ['results_discussion', 'Results and Discussion'], ['conclusion', 'Conclusion']].forEach(function (k) {
      var s = sec(k[0]);
      if (!s && k[0] === 'results_discussion' && (sec('results') || sec('discussion'))) {
        var r = sec('results'), d = sec('discussion');
        var n = (r ? r.words : 0) + (d ? d.words : 0);
        countRow(k[0], k[1], n, { story: 'body', index: (r || d).index, text: (r || d).heading }, { combined: [r, d].filter(Boolean).map(function (x) { return x.label + ' ' + x.words; }).join(' + '), tableWords: (r ? r.tableWords : 0) + (d ? d.tableWords : 0) });
        return;
      }
      if (s) countRow(k[0], k[1], s.words, { story: 'body', index: s.index, text: s.heading }, { heading: s.heading, tableWords: s.tableWords });
      else counts.push({ key: k[0], label: k[1], words: null, limit: limitText(rules[k[0]]), state: 'missing' });
    });
    var main = sum(body, function (p) { return countWords(p.countText); });
    var tb = sum(model.textboxes || [], function (p) { return countWords(p.countText); });
    var fn = sum(model.footnotes || [], function (n) { return sum(n.paragraphs, function (p) { return countWords(p.countText); }); });
    var en = sum(model.endnotes || [], function (n) { return sum(n.paragraphs, function (p) { return countWords(p.countText); }); });
    var total = main + (rules.totalIncludesNotes !== false ? tb + fn + en : 0);
    countRow('total', 'Total naskah', total, null, { main: main, textboxes: tb, footnotes: fn, endnotes: en });

    counts.forEach(function (c) {
      var st = c.state === 'ok' ? 'ok' : c.state === 'info' ? 'info' : c.state === 'missing' ? (c.key === 'total' ? 'info' : 'warn') : 'bad';
      var title = c.state === 'missing' ? c.label + ' tidak ditemukan' : c.label + ': ' + c.words + ' kata' + (c.limit ? ' (batas ' + c.limit + ')' : '');
      var detail = c.state === 'missing' ? (c.key === 'title' ? 'Judul naskah tidak terdeteksi sebelum abstrak/heading pertama.' : c.key === 'abstract' ? 'Tidak ada judul "Abstract"/"Abstrak" sebelum heading pertama.' : 'Heading "' + c.label + '" tidak terdeteksi sebagai heading utama.')
        : c.state === 'low' ? 'Kurang ' + (rulesFor(c.key).min - c.words) + ' kata dari batas minimal.' : c.state === 'high' ? 'Lebih ' + (c.words - rulesFor(c.key).max) + ' kata dari batas maksimal.' : '';
      if (c.combined) detail = (detail ? detail + ' ' : '') + 'Dijumlahkan dari ' + c.combined + '.';
      if (c.key === 'total') detail = (detail ? detail + ' ' : '') + 'Badan naskah ' + c.main + (c.textboxes ? ' + kotak teks ' + c.textboxes : '') + (c.footnotes ? ' + catatan kaki ' + c.footnotes : '') + (c.endnotes ? ' + catatan akhir ' + c.endnotes : '') + '. Header & footer tidak dihitung (sama seperti Word).';
      else if (c.tableWords && c.state !== 'missing') detail = (detail ? detail + ' ' : '') + (rules.countTables !== false ? 'Termasuk ' + c.tableWords + ' kata di dalam tabel.' : c.tableWords + ' kata di dalam tabel tidak dihitung.');
      add({ id: 'words:' + c.key, group: 'words', status: st, title: title, detail: detail, value: c.words, limit: c.limit, location: c.location });
    });
    function rulesFor(k) { return rules[k] || {}; }

    // ----- judul & how to cite -----
    var htc = findHowToCite(model);
    var hft = hfText(model);
    var journalHint = (/(journal\s+of[^\n|]*?|jurnal\s+[^\n|]*?)(?=\s*(?:\||\n|e-issn|p-issn|issn|vol\.|$))/i.exec(hft) || [])[1] || null;
    if (journalHint) journalHint = clean(journalHint).replace(/\s*\d+\s*$/, '');
    var cite = htc ? parseCitation(htc.text, title && title.text, journalHint) : null;
    var pageInfo = actualPages(model, o.pages);

    if (!htc) add({ id: 'cite:missing', group: 'cite', status: 'warn', title: 'How to cite tidak ditemukan', detail: 'Tidak ada baris "How to cite" / "To cite this article" di badan naskah, kotak teks, maupun header/footer halaman pertama.' });
    else {
      var where = htc.story === 'body' ? (body[htc.index].cell ? 'tabel halaman pertama' : 'badan naskah') : /footer/.test(htc.story) ? 'footer ' + (/first/.test(htc.story) ? 'halaman pertama' : 'halaman') : /header/.test(htc.story) ? 'header' : 'kotak teks';
      var citeLoc = { story: htc.story, index: htc.index, text: htc.paraText };
      // How to cite yang masih isian templat: "X(X), XX-XX", "Doi. xxxx", "Received: xx-xx-xxxx".
      var ph = (htc.text.match(/\bX\s*\(\s*X\s*\)|\bXX\s*[-–]\s*XX\b|\bx{3,}\b|\b(?:Year|Tahun)\b\)?|\bv?x+i?x+\b(?=[.\s]|$)/gi) || []).filter(function (x) { return /x|year|tahun/i.test(x); });
      var placeholder = ph.length > 0;
      if (placeholder) add({ id: 'cite:placeholder', group: 'cite', status: 'bad', title: 'How to cite masih berisi isian templat', detail: 'Bagian yang belum diisi: ' + ph.map(function (x) { return '"' + clean(x) + '"'; }).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(', ') + '. Isi volume/nomor, halaman, dan DOI artikel ini.', location: citeLoc });
      // --- rentang halaman ---
      if (placeholder && !(cite && cite.pageStart)) {
        // sudah dilaporkan sebagai isian templat — tidak perlu kartu "rentang tidak ditemukan"
      } else if (cite && cite.pageStart) {
        var cs = parseInt(cite.pageStart.replace(/\D/g, ''), 10), ce = parseInt(cite.pageEnd.replace(/\D/g, ''), 10);
        var want = pageInfo.count ? pageInfo.start + '–' + pageInfo.end : null;
        var st = 'ok', msgs = [];
        if (!pageInfo.count) { st = 'info'; msgs.push('Jumlah halaman dokumen tidak bisa dibaca, jadi rentang tidak bisa dibandingkan.'); }
        else {
          if (ce < cs) msgs.push('Halaman akhir (' + ce + ') lebih kecil dari halaman awal (' + cs + ').');
          if (cs !== pageInfo.start) msgs.push('Halaman awal tertulis ' + cs + ', padahal penomoran halaman dokumen dimulai dari ' + pageInfo.start + (pageInfo.startSet ? '' : ' (nomor awal belum diatur)') + '.');
          if (ce !== pageInfo.end) msgs.push('Halaman akhir tertulis ' + ce + ', padahal dokumen ' + pageInfo.count + ' halaman sehingga berakhir di halaman ' + pageInfo.end + '.');
          if (msgs.length) st = pageInfo.source === 'estimate' ? 'warn' : 'bad';
          if (!pageInfo.startSet && ce - cs + 1 === pageInfo.count) {
            msgs = ['Jumlah halaman sudah sama (' + pageInfo.count + '), tetapi penomoran halaman dokumen masih mulai dari 1. Atur di Insert › Page Number › Format Page Numbers › Start at: ' + cs + '.'];
            st = 'warn';
          }
        }
        var dashOk = /^–$/.test(cite.pageDash);
        if (st === 'ok' && msgs.length === 0) msgs.push('Sesuai: dokumen ' + pageInfo.count + ' halaman, halaman ' + pageInfo.start + '–' + pageInfo.end + '.');
        if (!dashOk) msgs.push('Rentang halaman memakai "' + cite.pageDash + '"; APA 7 memakai en dash (–).');
        var fixTo = (st === 'bad' || st === 'warn') && want && pageInfo.startSet !== false ? want : (!dashOk ? cs + '–' + ce : null);
        if (!pageInfo.startSet && ce - cs + 1 === pageInfo.count) fixTo = !dashOk ? cs + '–' + ce : null;
        add({ id: 'cite:pages', group: 'cite', status: st === 'ok' && !dashOk ? 'warn' : st, title: 'Rentang halaman: tertulis ' + cite.pagesTextFull + (want ? ', dokumen ' + want : ''),
          detail: msgs.join(' '), pages: pageInfo, location: citeLoc, where: where,
          fix: fixTo && fixTo !== cite.pagesTextFull ? { story: htc.story, index: htc.index, find: cite.pagesTextFull, replace: fixTo, label: 'Ubah jadi ' + fixTo } : null });
      } else if (cite && cite.articleNumber) {
        add({ id: 'cite:pages', group: 'cite', status: 'info', title: 'How to cite memakai nomor artikel (' + cite.articleNumber + ')', detail: 'Tidak ada rentang halaman yang perlu dibandingkan.', location: citeLoc, where: where, pages: pageInfo });
      } else {
        add({ id: 'cite:pages', group: 'cite', status: 'bad', title: 'Rentang halaman tidak ditemukan di How to cite', detail: 'Pola "Volume(Nomor), awal–akhir" tidak ditemukan. Dokumen ini ' + (pageInfo.count ? pageInfo.count + ' halaman (' + pageInfo.start + '–' + pageInfo.end + ').' : 'jumlah halamannya tidak terbaca.'), location: citeLoc, where: where, pages: pageInfo });
      }
      // "Page 1 of 226" di footer: angka sesudah "of" yang diketik manual harus = halaman akhir.
      // Hanya angka yang diketik manual; NUMPAGES/SECTIONPAGES (field) dihitung ulang oleh Word.
      var ofm = null;
      Object.keys(model.headerFooter || {}).some(function (k) {
        return (model.headerFooter[k] || []).some(function (p) {
          var mm = /\b(?:page|halaman|hal\.)\s*\d+\s*(?:of|dari)\s*(\d+)/i.exec(p.text);
          if (!mm) return false;
          var at = mm.index + mm[0].length - mm[1].length;
          if ((p.fields || []).some(function (f) { return at >= f.start && at < f.end; })) return false;
          ofm = mm; return true;
        });
      });
      if (ofm && pageInfo.count && parseInt(ofm[1], 10) !== pageInfo.end) {
        add({ id: 'cite:pageof', group: 'cite', status: 'warn', title: 'Footer "' + clean(ofm[0]) + '" tidak sesuai', detail: 'Angka total di footer ' + ofm[1] + ', padahal halaman terakhir dokumen ' + pageInfo.end + '.', location: null });
      }

      // --- judul ---
      if (!title) add({ id: 'cite:title', group: 'cite', status: 'warn', title: 'Judul naskah tidak terdeteksi', detail: 'Judul tidak bisa dibandingkan dengan How to cite.', location: citeLoc });
      else if (!cite || !cite.title) add({ id: 'cite:title', group: 'cite', status: 'warn', title: 'Judul di How to cite tidak terbaca', detail: 'Pastikan susunannya: Penulis (Tahun). Judul. Nama Jurnal, Volume(Nomor), halaman.', location: citeLoc });
      else {
        var a = fold(cite.title), b = fold(title.text);
        var sim = Math.round(similarity(cite.title, title.text) * 100);
        var res = { id: 'cite:title', group: 'cite', location: citeLoc, manuscript: title.text, cited: cite.title, similarity: sim };
        if (a === b) { res.status = 'ok'; res.title = 'Judul sesuai dengan judul naskah'; res.detail = ''; }
        else if (a.toLowerCase() === b.toLowerCase()) {
          var tcC = titleCaseRatio(cite.title), tcM = titleCaseRatio(title.text);
          if (tcM > 0.6 && tcC < 0.4) {
            // Judul artikel di dalam referensi (How to cite) ditulis sentence case menurut APA,
            // walaupun judul naskahnya Title Case. Ini benar, bukan ketidaksesuaian.
            res.status = 'ok'; res.title = 'Judul sesuai (How to cite memakai sentence case gaya referensi)'; res.detail = '';
          } else {
            res.status = 'warn'; res.title = 'Judul sama, tetapi kapitalisasinya berbeda';
            res.detail = tcC > 0.6 && tcM < 0.4 ? 'How to cite memakai Title Case, sedangkan judul naskah sentence case. APA 7 menulis judul artikel dengan sentence case — samakan dengan judul naskah.' : 'Huruf kapital pada beberapa kata berbeda.';
            res.diff = diffCase(cite.title, title.text);
            if (title.text.length <= 250 && cite.title.length <= 250) res.fix = { story: htc.story, index: htc.index, find: cite.title, replace: cleanTitleForCite(title.text), label: 'Samakan dengan judul naskah' };
          }
        } else {
          res.status = sim >= 50 ? 'bad' : 'bad';
          res.title = sim >= 50 ? 'Judul berbeda dari judul naskah (' + sim + '% kata sama)' : 'Judul di How to cite tidak cocok dengan judul naskah';
          res.detail = 'Kata yang dicoret hanya ada di How to cite; kata hijau ada di judul naskah.';
          res.diff = diffWords(cite.title, title.text);
          if (sim >= 50 && title.text.length <= 250 && cite.title.length <= 250) res.fix = { story: htc.story, index: htc.index, find: cite.title, replace: cleanTitleForCite(title.text), label: 'Samakan dengan judul naskah' };
        }
        add(res);
      }

      // --- metadata lain ---
      var meta = [];
      var vm = /vol(?:ume)?\.?\s*(\d+)\s*,?\s*(?:no|nomor|issue|iss)\.?\s*(\d+)/i.exec(hft);
      if (cite && cite.volume && vm && (vm[1] !== cite.volume || (cite.issue && vm[2] !== String(cite.issue).replace(/\D/g, '')))) meta.push({ bad: true, text: 'Volume/nomor tertulis ' + cite.volume + '(' + (cite.issue || '-') + '), header menyebut Vol. ' + vm[1] + ' No. ' + vm[2] + '.' });
      var hy = /vol[^\n]{0,40}?((?:19|20)\d{2})/i.exec(hft);
      if (cite && cite.year && hy && hy[1] !== cite.year) meta.push({ bad: true, text: 'Tahun tertulis ' + cite.year + ', header menyebut ' + hy[1] + '.' });
      var hdoi = /\b(10\.\d{4,9}\/[^\s"<>]+)/.exec(hft);
      if (cite && cite.doi && hdoi && hdoi[1].replace(/[.,;]+$/, '').toLowerCase() !== cite.doi.toLowerCase()) meta.push({ bad: true, text: 'DOI berbeda dengan DOI di header (' + hdoi[1].replace(/[.,;]+$/, '') + ').' });
      var vi = cite && cite.doi && /v(\d+)i(\d+)/i.exec(cite.doi);
      if (vi && cite.volume && (vi[1] !== cite.volume || (cite.issue && vi[2] !== String(cite.issue).replace(/\D/g, '')))) meta.push({ bad: true, text: 'DOI memuat v' + vi[1] + 'i' + vi[2] + ', tetapi volume/nomor tertulis ' + cite.volume + '(' + (cite.issue || '-') + ').' });
      if (cite && cite.journal && journalHint && !placeholder && !sameJournal(cleanJournal(cite.journal), journalHint)) meta.push({ bad: true, text: 'Nama jurnal "' + cleanJournal(cite.journal) + '" berbeda dengan header ("' + journalHint + '").' });
      if (cite && cite.doi && /\bdoi\s*[.:]\s*https?:/i.test(htc.text)) meta.push({ bad: false, text: 'Hapus awalan "' + (/\bdoi\s*[.:]/i.exec(htc.text) || ['Doi.'])[0] + '" sebelum tautan DOI — APA 7 cukup menulis https://doi.org/….' });
      if (cite && !cite.doi && !placeholder) meta.push({ bad: false, text: 'Tidak ada DOI di How to cite.' });
      if (cite && cite.doi && !/https:\/\/doi\.org\/10\./i.test(htc.text) && !/\bdoi\s*[.:]\s*https?:/i.test(htc.text)) meta.push({ bad: false, text: 'Tulis DOI sebagai tautan lengkap https://doi.org/' + cite.doi + ' (APA 7).' });
      // DOI terpotong: berhenti di pola volume/nomor (…/jepsi.v2i2.) tanpa nomor artikel, atau
      // berakhir dengan pemisah. DOI artikel di jurnal ini biasanya …v2i2.1292.
      var rawDoi = cite && cite.doi ? (/\b(10\.\d{4,9}\/[^\s"<>]+)/.exec(htc.text) || [])[1] || '' : '';
      if (cite && cite.doi && (/v\d+i\d+$/i.test(cite.doi) || /[\/\-_]$/.test(cite.doi) || /\.$/.test(rawDoi) && /v\d+i\d+\.$/i.test(rawDoi)))
        meta.push({ bad: true, text: 'DOI tampak belum lengkap: ' + rawDoi.replace(/\s+$/, '') + ' — nomor artikel di akhir DOI belum ada.' });
      // penulis vs byline
      var authors = cite ? citationAuthors(cite.authorsText) : null;
      var byline = title ? bylineNames(body, title.index + 1, Math.min(absIndex, firstHead)) : [];
      if (authors && authors.length && byline.length) {
        var problems = [];
        if (authors.length !== byline.length) {
          var missingBy = byline.filter(function (b) { return !authors.some(function (a) { return fold(b.name).toLowerCase().indexOf(fold(a.surname).toLowerCase()) >= 0; }); }).map(function (b) { return b.name; });
          problems.push('How to cite menyebut ' + authors.length + ' penulis, byline ' + byline.length + ' (' + byline.map(function (x) { return x.name; }).join(', ') + ').' + (missingBy.length ? ' Belum ada di How to cite: ' + missingBy.join(', ') + '.' : ''));
        }
        authors.forEach(function (au, i) {
          var by = byline[i]; if (!by) return;
          var sur = fold(au.surname).toLowerCase(), last = fold(by.tokens[by.tokens.length - 1]).toLowerCase(), firstTok = fold(by.tokens[0]).toLowerCase();
          if (sur !== last && sur !== firstTok && fold(by.name).toLowerCase().indexOf(sur) < 0) {
            var elsewhere = byline.findIndex(function (x) { return fold(x.name).toLowerCase().indexOf(sur) >= 0; });
            var typo = elsewhere < 0 && levenshtein(sur, last) <= 2 && sur.length > 3;
            problems.push(elsewhere >= 0 ? au.surname + ' tertulis di urutan ' + (i + 1) + ', di byline urutan ' + (elsewhere + 1) + '.' : typo ? 'Ejaan "' + au.surname + '" berbeda dengan byline "' + by.name + '".' : au.surname + ' tidak ada di byline.');
            return;
          }
          var given = by.tokens.filter(function (w) { return fold(w).toLowerCase() !== sur; });
          var want = initialsOfName(given);
          if (au.initials && want && want !== au.initials) problems.push('Inisial ' + au.surname + ' tertulis ' + au.initials.split('').join('. ') + '., seharusnya ' + want.split('').join('. ') + '. (byline "' + by.name + '").');
        });
        if (problems.length) meta.push({ bad: true, text: 'Penulis: ' + problems.join(' ') });
      }
      add({ id: 'cite:meta', group: 'cite', status: meta.some(function (x) { return x.bad; }) ? 'bad' : meta.length ? 'warn' : 'ok',
        title: meta.length ? 'Data lain di How to cite perlu dicek' : 'Penulis, tahun, volume/nomor, jurnal & DOI konsisten',
        detail: meta.map(function (x) { return x.text; }).join(' '), items: meta, location: citeLoc,
        checked: { authors: !!(authors && byline.length), header: !!hft.trim() } });
      if (cite && cite.year && !placeholder) {
        var punct = punctuationCheck(htc, cite);
        add({ id: 'cite:punct', group: 'cite', status: punct.length ? 'warn' : 'ok', title: punct.length ? 'Tanda baca How to cite perlu dicek' : 'Tanda baca How to cite rapi',
          detail: punct.length ? punct.join('; ') + '.' : '', location: citeLoc });
      }
    }

    // ----- halaman judul: nomor afiliasi & nama jurnal di header/footer -----
    frontMatterChecks(model, body, title, Math.min(absIndex, firstHead), cite, hft).forEach(add);
    // ----- article history & header/footer (dari pemeriksa word-template) -----
    historyChecks(model, body, firstHead, cite, rules, o.today ? new Date(o.today) : new Date()).forEach(add);
    hfChecks(model, title, cite, pageInfo, title ? bylineNames(body, title.index + 1, Math.min(absIndex, firstHead)) : []).forEach(add);

    // ----- kata kunci -----
    var kw = findKeywords(body, firstHead);
    if (!kw || !kw.items.length) add({ id: 'kw', group: 'keywords', status: 'warn', title: 'Kata kunci tidak ditemukan', detail: 'Pastikan ada "Keywords:" / "Kata kunci:" sebelum Introduction.' });
    else {
      var list = kw.items.map(function (x) { return x.text; });
      var sorted = list.slice().sort(cmp);
      var firstBad = -1;
      for (var q = 1; q < list.length; q++) if (cmp(list[q - 1], list[q]) > 0) { firstBad = q; break; }
      var nst = within(list.length, rules.keywords);
      var kwRes = { id: 'kw', group: 'keywords', location: { story: 'body', index: kw.heading.index, text: kw.heading.text }, items: list, sorted: sorted };
      if (firstBad < 0) { kwRes.status = 'ok'; kwRes.title = list.length + ' kata kunci, sudah alfabetis'; kwRes.detail = list.join('; ') + '.'; }
      else {
        kwRes.status = 'bad'; kwRes.title = 'Kata kunci belum alfabetis';
        kwRes.detail = '"' + list[firstBad] + '" seharusnya sebelum "' + list[firstBad - 1] + '". Urutan yang benar: ' + sorted.join('; ') + '.';
        kwRes.fix = { kind: 'keywords', items: kw.items, sorted: sorted, label: 'Urutkan kata kunci' };
      }
      add(kwRes);
      if (nst === 'low' || nst === 'high') add({ id: 'kw:count', group: 'keywords', status: 'warn', title: 'Jumlah kata kunci ' + list.length + ' (batas ' + limitText(rules.keywords) + ')', detail: nst === 'low' ? 'Tambahkan kata kunci.' : 'Kurangi kata kunci.', location: kwRes.location });
    }

    return {
      checks: checks, counts: counts, sections: sections, title: title, howToCite: htc, citation: cite, pages: pageInfo,
      assets: { tables: model.tables || 0, images: model.images || 0 },
      keywords: kw, abstract: abs, rules: rules,
      summary: { bad: checks.filter(function (c) { return c.status === 'bad'; }).length, warn: checks.filter(function (c) { return c.status === 'warn'; }).length }
    };
  }

  // ---------- LAPORAN KOMENTAR ----------
  // Setiap hasil cek → { id, status, loc: { story, index, find? }, text }. Lokasi badan naskah
  // memakai indeks paragraf model (dipetakan ke paragraf Word oleh pemanggil); How to cite di
  // header/footer ditempel di judul naskah karena Word tidak mengizinkan komentar di footer.
  // opts.includeOk: sertakan juga jumlah kata & hasil yang sudah sesuai (tanpa sorotan).
  function nf(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
  function reportComments(r, opts) {
    var o = opts || {}, out = [];
    var titleLoc = r.title ? { story: 'body', index: r.title.index } : null;
    var htc = r.howToCite, cite = r.citation || {};
    var inBody = htc && htc.story === 'body';
    var whereNote = htc && !inBody ? ' (How to cite ada di ' + (/footer/.test(htc.story) ? 'footer' : /header/.test(htc.story) ? 'header' : 'kotak teks') + (/first/.test(htc.story) ? ' halaman pertama' : '') + ')' : '';
    function citeLoc(find) { return inBody ? { story: 'body', index: htc.index, find: find || null } : titleLoc; }
    function label(st) { return st === 'bad' ? 'Perlu diperbaiki — ' : st === 'warn' ? 'Perlu dicek — ' : ''; }
    // Judul yang berbagi paragraf dengan isinya ("Abstract: …", "Keywords: …") → hanya labelnya.
    function headLoc(loc) {
      if (!loc) return titleLoc;
      var t = String(loc.text || '').replace(/^[\s\u200b]+/, ''), m = /^(abstract|abstrak|key\s*words?|kata[\s-]*kunci|index\s+terms)\b\s*[:.]?/i.exec(t);
      return { story: 'body', index: loc.index, find: m && countWords(t) > 3 ? m[0].trim() : null };
    }
    function push(c, loc, text) {
      if (!loc) return;
      if ((c.status === 'ok' || c.status === 'info') && !o.includeOk) return;
      out.push({ id: c.id, status: c.status, loc: loc, text: text });
    }
    r.checks.forEach(function (c) {
      if (c.group === 'words') {
        var row = r.counts.find(function (x) { return 'words:' + x.key === c.id; }) || {};
        var loc = c.location ? headLoc(c.location) : titleLoc;
        if (row.state === 'missing' && row.key === 'title') return;
        if (row.state === 'missing') { push(c, titleLoc, label(c.status) + 'Bagian ' + row.label + ' tidak ditemukan sebagai heading utama, jadi jumlah katanya tidak bisa diperiksa.'); return; }
        var t = 'Jumlah kata ' + row.label + ': ' + nf(row.words) + ' kata';
        if (row.key === 'total') t += ' (badan naskah ' + nf(row.main) + (row.textboxes ? ' + kotak teks ' + row.textboxes : '') + (row.footnotes ? ' + catatan kaki ' + row.footnotes : '') + (row.endnotes ? ' + catatan akhir ' + row.endnotes : '') + '; header & footer tidak dihitung)';
        else if (row.combined) t += ' (' + row.combined + ')';
        else if (row.tableWords) t += r.rules.countTables !== false ? ' (termasuk ' + row.tableWords + ' kata di tabel)' : ' (' + row.tableWords + ' kata di tabel tidak dihitung)';
        if (row.limit) t += '. Batas ' + row.limit + (row.state === 'ok' ? ' — sesuai.' : row.state === 'low' ? ' — kurang ' + nf(r.rules[row.key].min - row.words) + ' kata.' : ' — lebih ' + nf(row.words - r.rules[row.key].max) + ' kata.');
        else t += '.';
        push(c, loc, label(c.status) + t);
        return;
      }
      if (c.id === 'cite:missing') { push(c, titleLoc, label(c.status) + c.title + '. ' + c.detail); return; }
      if (c.id === 'cite:pages') {
        var pt = label(c.status) + 'Rentang halaman How to cite' + whereNote + ': ' + c.title.replace(/^Rentang halaman:\s*/, '') + '. ' + c.detail;
        if (c.fix) pt += ' Ubah menjadi ' + c.fix.replace + '.';
        push(c, citeLoc(cite.pagesTextFull), pt);
        return;
      }
      if (c.id === 'cite:title') {
        var tp = [label(c.status) + 'Judul di How to cite' + whereNote + ': ' + c.title.charAt(0).toLowerCase() + c.title.slice(1) + '.'];
        if (c.detail && c.status !== 'ok') tp.push(c.detail.replace(/^Kata yang dicoret[^.]*\.\s*/, ''));
        if (c.cited && c.status !== 'ok') tp.push('Tertulis: "' + c.cited + '". Judul naskah: "' + c.manuscript + '".');
        push(c, inBody && cite.title ? citeLoc(cite.title) : titleLoc, tp.filter(Boolean).join(' '));
        return;
      }
      if (c.id === 'cite:meta') {
        var mt = c.items && c.items.length ? label(c.status) + 'How to cite' + whereNote + ': ' + c.items.map(function (x) { return x.text; }).join(' ') : 'How to cite' + whereNote + ': penulis, tahun, volume/nomor, jurnal & DOI konsisten.';
        push(c, citeLoc(htc ? htc.label : null), mt);
        return;
      }
      if (c.id === 'cite:pageof') { push(c, titleLoc, label(c.status) + c.title + '. ' + c.detail); return; }
      if (c.id === 'cite:punct') { push(c, citeLoc(null), label(c.status) + c.title + whereNote + (c.detail ? ': ' + c.detail : '.')); return; }
      if (c.group === 'front' || c.group === 'history' || c.group === 'hf') {
        var floc = c.location && c.location.story === 'body' ? { story: 'body', index: c.location.index } : titleLoc;
        var fwhere = c.location && c.location.story !== 'body' ? ' (di ' + (/footer/.test(c.location.story) ? 'footer' : 'header') + (/first/.test(c.location.story) ? ' halaman pertama' : '') + ')' : '';
        push(c, floc, label(c.status) + c.title + fwhere + '. ' + (c.detail || ''));
        return;
      }
      if (c.group === 'keywords') {
        var kloc = c.location ? headLoc(c.location) : titleLoc;
        if (c.id === 'kw' && c.status === 'bad') push(c, kloc, label(c.status) + 'Kata kunci belum alfabetis. ' + c.detail);
        else if (c.id === 'kw' && c.status === 'ok') push(c, kloc, 'Kata kunci (' + c.items.length + ') sudah alfabetis.');
        else push(c, kloc, label(c.status) + c.title + '. ' + (c.detail || ''));
      }
    });
    return out;
  }

  function cleanTitleForCite(t) { return clean(t).replace(/[.\s]+$/, ''); }
  function diffCase(a, b) {
    var A = clean(a).split(' '), B = clean(b).split(' ');
    if (A.length !== B.length) return diffWords(a, b);
    return B.map(function (w, i) { return A[i] === w ? { op: 'eq', text: w } : { op: 'case', text: w, was: A[i] }; });
  }

  // Halaman sebenarnya: nomor awal dari Format Page Numbers bagian pertama + jumlah halaman.
  function actualPages(model, given) {
    var start = model.section && model.section.pgStart != null ? model.section.pgStart : 1;
    var startSet = !!(model.section && model.section.pgStart != null);
    var count = null, source = null;
    if (given && given.count) { count = given.count; source = given.source || 'layout'; }
    else if (model.app && model.app.pages) { count = model.app.pages; source = 'file'; }
    else if (model.layoutHints) { count = model.layoutHints.lastRenderedPageBreaks + model.layoutHints.pageBreaks + 1; source = 'estimate'; }
    return { start: start, startSet: startSet, count: count, end: count ? start + count - 1 : null, source: source, restarts: model.section ? model.section.restarts : 0 };
  }

  var api = {
    countWords: countWords, analyze: analyze, defaultRules: defaultRules, detectHeadings: detectHeadings,
    parseCitation: parseCitation, similarity: similarity, diffWords: diffWords, titleCaseRatio: titleCaseRatio,
    reportComments: reportComments,
    parseDate: parseDate, extractHistory: extractHistory, issueInfo: issueInfo,
    findAbstract: findAbstract, findKeywords: findKeywords, findTitle: findTitle, findHowToCite: findHowToCite, compareKeywords: cmp, fold: fold
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.TemplateCore = api;
})(typeof window !== 'undefined' ? window : this);
