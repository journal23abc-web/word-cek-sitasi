/* ============================================================
   TASK PANE UI — Cek Sitasi untuk Word
   Validator (saran ala Paperpal) · Tautan · Konversi APA 7 / IEEE / Harvard · cek online CrossRef
   · laporan komentar per tab dan laporan keseluruhan (satu dokumen)
   ============================================================ */
(function () {
  'use strict';
  var AC = window.AddinCore;
  var WB = window.WordBridge;
  var CM = window.CitationManagers;
  var RC = window.ReportCore;
  var TC = window.TemplateCore;
  var DR = window.DocxReader;
  var TM = window.TermCore;
  var $ = function (id) { return document.getElementById(id); };

  var CAT_LABEL = { citation: 'Sitasi', reference: 'Referensi', match: 'Kecocokan', online: 'Online', consistency: 'Dokumen' };
  var STYLE_NAME = AC.SUPPORTED; // apa7, ieee, harvard, harvard-emerald

  var state = {
    paras: null, st: null, styleId: null, detect: null, result: null,
    suggestions: [], online: {}, onlineRun: 0, onlineTotal: 0, onlineDone: 0,
    filter: 'all', openId: null, busy: false, pending: false, lastHash: null,
    annMap: {}, annIds: [], suppressUntil: 0, convPlan: null, convSnapshot: null, linkPlan: null,
    metaFilter: 'all', scopusDb: null, scopusLoading: false, scopus: null,
    managedScan: null, managedAt: 0, managedCount: -1, managed: null, report: null, lastReportBase64: null, onlinePromise: null, scopusPromise: null,
    tpl: null, tplBusy: false, term: null, termBusy: false
  };

  // ---------- pengaturan (tersimpan per perangkat) ----------
  var SETTINGS_KEY = 'cekSitasi.settings.v1';
  var settings = { auto: true, underline: true, online: true, track: false, years: 10, scopus: false, linkMode: '', linkColor: '0563C1', reportMode: '', reportHl: true, tplRules: null };
  try { var saved = JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}'); Object.keys(saved).forEach(function (k) { settings[k] = saved[k]; }); } catch (e) { /* storage tidak tersedia */ }
  function saveSettings() { try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings)); } catch (e) { /* abaikan */ } }
  var DISMISS_KEY = 'cekSitasi.dismissed.v1';
  var dismissed = new Set();
  try { (JSON.parse(localStorage.getItem(DISMISS_KEY) || '[]')).forEach(function (k) { dismissed.add(k); }); } catch (e) { /* abaikan */ }
  function saveDismissed() { try { localStorage.setItem(DISMISS_KEY, JSON.stringify(Array.from(dismissed).slice(-500))); } catch (e) { /* abaikan */ } }

  // ---------- util ----------
  function esc(t) { var d = document.createElement('div'); d.textContent = t == null ? '' : String(t); return d.innerHTML; }
  // Status: pesan proses tetap tampil; pesan selesai hilang sendiri; error tetap sampai ada pesan baru.
  var statusTimer;
  function setStatus(msg, kind) {
    var el = $('status');
    clearTimeout(statusTimer);
    el.className = 'status' + (kind === 'err' ? ' err' : kind === 'busy' ? ' busy' : '');
    el.innerHTML = (kind === 'busy' ? '<span class="spin"></span>' : '') + esc(msg || '');
    if (msg && kind !== 'err' && kind !== 'busy') statusTimer = setTimeout(function () { el.innerHTML = ''; el.className = 'status'; }, 6000);
  }
  var toastTimer;
  function toast(msg) {
    var t = $('toast'); t.textContent = msg; t.classList.add('show');
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.classList.remove('show'); }, 2200);
  }
  function hashParas(paras) {
    var h = 0, s = paras.map(function (p) { return p.text; }).join('\u0001');
    for (var i = 0; i < s.length; i++) { h = ((h << 5) - h + s.charCodeAt(i)) | 0; }
    return h + ':' + s.length;
  }
  function snapshotOf(indexes) {
    var snap = {};
    indexes.forEach(function (i) { if (state.paras[i]) snap[i] = state.paras[i].text; });
    return snap;
  }
  function errMsg(e) { return (e && (e.message || e.debugInfo && e.debugInfo.message)) || String(e); }

  // ---------- tab ----------
  // Navigasi fitur berupa rel ikon di sisi kanan panel (seperti Paperpal).
  var TABS = ['validator', 'tpl', 'term', 'meta', 'link', 'convert', 'report', 'settings'];
  function showTab(name) {
    document.querySelectorAll('.tab').forEach(function (b) {
      var on = b.dataset.tab === name; b.classList.toggle('active', on); b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    TABS.forEach(function (n) { $('tab-' + n).hidden = n !== name; });
    window.scrollTo(0, 0);
    if (name === 'tpl' && !state.tpl && !state.tplBusy) runTemplate();
    if (name === 'term' && !state.term && !state.termBusy) runTerms();
    if (name === 'convert') syncConvertTab();
    refreshOnOpen(name);
    if (name === 'report') renderReportCounts();
    if (name === 'meta') { renderMeta(); if (settings.scopus) loadScopus(); }
  }

  // ================= PEMERIKSAAN =================
  function runCheck(opts) {
    var o = opts || {};
    if (state.busy) { state.pending = true; return Promise.resolve(); }
    state.busy = true;
    $('btnCheck').classList.add('busy');
    if (!o.silent) setStatus('Memeriksa dokumen…', 'busy');
    return WB.readParagraphs().then(function (paras) {
      var hash = hashParas(paras);
      if (!o.force && hash === state.lastHash) { if (!o.silent) setStatus(statusLine()); return; }
      var changed = !!state.lastHash && hash !== state.lastHash;
      state.lastHash = hash;
      state.paras = paras;
      return refreshManaged(paras, o.force).then(function () { return analyse(paras); }).then(function () { if (changed) afterDocChange(); });
    }).catch(function (e) {
      setStatus('Gagal membaca dokumen: ' + errMsg(e), 'err');
    }).then(function () {
      state.busy = false;
      $('btnCheck').classList.remove('busy');
      if (state.pending) { state.pending = false; runCheck({ silent: true }); }
    });

    function analyse(paras) {
      // Kode field Zotero/Mendeley yang sedang ditampilkan (Alt+F9) tidak ikut dibaca.
      var masked = CM ? paras.map(function (p) { var t = CM.maskFieldCodes(p.text); return t === p.text ? p : Object.assign({}, p, { text: t }); }) : paras;
      state.st = AC.structure(masked);
      state.detect = AC.detectStyle(state.st);
      var sel = $('styleSel').value;
      state.styleId = sel === 'auto' ? state.detect.styleId : sel;
      state.result = AC.validate(state.st, state.styleId);
      state.suggestions = state.result.suggestions.slice();
      renderBadge();
      return WB.checkItalics(state.result.italicPlan).then(function (bad) {
        bad.forEach(function (b) {
          var r = state.st.refs[b.refIndex];
          state.suggestions.push({
            id: 'it' + b.refIndex, key: 'italic§' + AC.norm(r.line).slice(0, 200), kind: 'italic', category: 'reference', severity: 'suggestion',
            title: 'Cetak miring belum sesuai ' + STYLE_NAME[state.styleId],
            description: 'Bagian berikut seharusnya dicetak miring: ' + b.segments.map(function (g) { return g.text; }).join('; ') + '.',
            paraIndex: r.paraIndex, offset: r.leading, length: Math.max(1, r.text.trim().length), refIndex: b.refIndex,
            segments: b.segments, original: r.line, canApply: true, actionLabel: 'Cetak miring'
          });
        });
      }).catch(function () { /* versi Word lama: lewati cek cetak miring */ }).then(function () {
        if (CM) state.suggestions = CM.protectSuggestions(state.suggestions, state.managed, state.st);
        renderAll();
        if (!o.silent) setStatus(statusLine());
        if (settings.underline) refreshAnnotations();
        runOnline();
        if (state.scopusDb) state.scopus = AC.scopusStatuses(state.result.references, state.scopusDb);
        if (!$('tab-report').hidden) renderReportCounts();
      });
    }
  }

  // ---------- pembaruan otomatis fitur lain ----------
  // Validator & Metadata ikut runCheck. Template & Istilah membaca file utuh (lebih berat), jadi
  // diperbarui ±3 detik setelah ketikan terakhir bila tabnya sedang terbuka; bila tidak, ditandai
  // usang dan diperbarui saat tabnya dibuka. Pratinjau Tautkan/Konversi juga dibuat ulang.
  var deepTimer;
  function isStale(x) { return !!(x && x.hash && x.hash !== state.lastHash); }
  function visible(tab) { return !$('tab-' + tab).hidden; }
  function afterDocChange() {
    if (visible('convert')) syncConvertTab();
    if (state.convPlan) { state.convPlan = null; state.convStale = true; $('btnConvApply').disabled = true; }
    if (state.linkPreviewShown && visible('link')) linkPreview().catch(function () { /* abaikan */ });
    clearTimeout(deepTimer);
    deepTimer = setTimeout(deepRefresh, 3000);
  }
  function deepRefresh() {
    if (state.tplBusy || state.termBusy || state.busy) { deepTimer = setTimeout(deepRefresh, 1500); return; }
    if (visible('tpl') && isStale(state.tpl)) runTemplate({ silent: true });
    else if (visible('term') && isStale(state.term)) runTerms({ silent: true });
    else if (visible('convert') && state.convStale) convPreview();
    else if (visible('report') && state.reportPreviewShown) reportPreview().catch(function () { /* abaikan */ });
  }
  function refreshOnOpen(name) {
    if (name === 'tpl' && isStale(state.tpl)) runTemplate({ silent: true });
    if (name === 'term' && isStale(state.term)) runTerms({ silent: true });
    if (name === 'convert' && state.convStale) convPreview();
    if (name === 'link' && state.linkPreviewShown && state.linkPlan && state.linkPlanHash !== state.lastHash) linkPreview().catch(function () { /* abaikan */ });
  }
  // CrossRef untuk Konversi: hasil disimpan selama panel terbuka supaya pratinjau ulang cepat.
  var crCache = {};
  function cachedFetch(url, init) {
    if (!crCache[url]) crCache[url] = fetch(url, init).then(function (r) {
      if (!r.ok && r.status !== 404) throw new Error('HTTP ' + r.status);
      return (r.status === 404 ? Promise.resolve(null) : r.json()).then(function (data) { return { ok: r.ok, status: r.status, data: data }; });
    }).catch(function (e) { delete crCache[url]; throw e; });
    return crCache[url].then(function (x) { return { ok: x.ok, status: x.status, json: function () { return Promise.resolve(x.data); } }; });
  }

  // ---------- Zotero / Mendeley / EndNote ----------
  // Pindaian OOXML diulang bila diminta, bila jumlah paragraf berubah, atau setelah 30 detik;
  // di antaranya hasil pindaian lama dipetakan ulang ke paragraf lewat teksnya.
  function refreshManaged(paras, force) {
    if (!CM) return Promise.resolve();
    // Dokumen besar (banyak gambar) membuat pindaian lambat → jarak pindai otomatis diperpanjang.
    var every = state.managedCost > 1500 ? 120000 : 30000;
    var need = force || !state.managedScan || state.managedCount !== paras.length || Date.now() - state.managedAt > every;
    var t0 = Date.now();
    var scan = need && WB.scanCitationManagers ? WB.scanCitationManagers().then(function (res) {
      state.managedScan = res || { paragraphs: [], managers: {}, found: false };
    }, function () {
      if (!state.managedScan) state.managedScan = { paragraphs: [], managers: {}, found: false, failed: true };
    }).then(function () { state.managedAt = Date.now(); state.managedCost = Date.now() - t0; state.managedCount = paras.length; }) : Promise.resolve();
    return scan.then(function () { state.managed = CM.mapToWord(paras.map(function (p) { return p.text; }), state.managedScan); });
  }
  // Dipanggil tepat sebelum menulis ke dokumen: pastikan peta bagian terkelola masih baru.
  function freshManaged() {
    if (!CM || Date.now() - state.managedAt < 4000) return Promise.resolve();
    return WB.readParagraphs().then(function (paras) { return refreshManaged(paras, true); }).catch(function () { /* pakai peta lama */ });
  }
  function managedBlockError(s) {
    if (!CM || !s) return null;
    var again = CM.protectSuggestions([s], state.managed, state.st)[0];
    return again.managedBy && !again.canApply ? new Error(again.blockedReason) : null;
  }

  function statusLine() {
    if (!state.st) return '';
    var st = state.st;
    var t = st.refs.length + ' referensi · ' + (state.result ? state.result.stats.citations : 0) + ' sitasi';
    if (st.headingIndex < 0) t = 'Heading daftar pustaka tidak ditemukan';
    return t + ' · diperiksa ' + new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
  }

  function renderBadge() {
    var b = $('styleBadge'), d = state.detect;
    b.hidden = false;
    var auto = $('styleSel').value === 'auto';
    b.textContent = auto ? STYLE_NAME[state.styleId] + (d && d.confidence ? ' · ' + d.confidence + '%' : '') : STYLE_NAME[state.styleId] + ' (manual)';
    b.parentNode.title = auto ? 'Gaya terdeteksi otomatis: ' + STYLE_NAME[state.styleId] + (d && d.confidence ? ' (keyakinan ' + d.confidence + '%)' : '') : 'Gaya dipilih manual: ' + STYLE_NAME[state.styleId];
    b.title = d && d.note ? d.note : '';
  }

  // ---------- cek metadata online (CrossRef) ----------
  // Hasil disimpan per (gaya|teks referensi) supaya tidak diulang saat dokumen diedit.
  // Hasil gagal (jaringan putus, CrossRef sibuk) tidak disimpan permanen: dicoba lagi pada
  // pemeriksaan berikutnya setelah ONLINE_RETRY_MS, jadi status "error" tidak menempel terus.
  var ONLINE_RETRY_MS = 30000;
  function onlineNeedsRun(rec) { return !rec || (rec.status === 'error' && Date.now() >= (rec.retryAt || 0)); }
  function runOnline() {
    if (!state.result || !settings.online) { renderSummary(); renderMeta(); return; }
    var run = ++state.onlineRun;
    var refs = state.result.references, styleId = state.styleId, st = state.st;
    var queue = refs.filter(function (r) { return onlineNeedsRun(state.online[styleId + '|' + r.raw]); });
    state.onlineTotal = refs.length; state.onlineDone = refs.length - queue.length;
    renderSummary(); renderMeta();
    var workers = [0, 1, 2].map(function () {
      return (function next() {
        if (run !== state.onlineRun || !queue.length) return Promise.resolve();
        var ref = queue.shift();
        return AC.checkMetadata(st, styleId, ref).then(function (rec) {
          rec = rec || { status: 'none' };
          if (rec.status === 'error') rec.retryAt = Date.now() + ONLINE_RETRY_MS;
          state.online[styleId + '|' + ref.raw] = rec;
        }).catch(function (e) {
          state.online[styleId + '|' + ref.raw] = { status: 'error', note: errMsg(e), retryAt: Date.now() + ONLINE_RETRY_MS };
        }).then(function () {
          if (run !== state.onlineRun) return;
          state.onlineDone++;
          renderSummary(); renderMeta(true);
          if (!$('tab-report').hidden) renderReportCounts();
          return next();
        });
      })();
    });
    state.onlinePromise = Promise.all(workers);
    return state.onlinePromise;
  }

  // Satu baris metadata per referensi (DOI + Scopus + tahun), dihitung ulang terhadap dokumen terkini.
  function metaRows() {
    if (!state.result) return [];
    var yr = AC.yearRange(state.result.references, settings.years);
    var old = new Set(yr.outRange.map(function (x) { return x.ref; }));
    var scop = state.scopus || [];
    return state.result.references.map(function (ref, i) {
      var rec = state.online[state.styleId + '|' + ref.raw] || null;
      var idx = AC.refIndexOfRaw(state.st, ref.raw);
      var sc = scop.find(function (x) { return x.ref === ref; }) || null;
      return { i: i, ref: ref, rec: rec, refIndex: idx, paraIndex: idx >= 0 ? state.st.refs[idx].paraIndex : null, old: old.has(ref), scopus: sc };
    });
  }
  function metaCounts(rows) {
    var c = { ok: 0, bad: 0, nodoi: 0, pending: 0, error: 0 };
    rows.forEach(function (r) {
      var st = r.rec ? r.rec.status : 'pending';
      if (st === 'valid' || st === 'minor') c.ok++;
      else if (st === 'mismatch' || st === 'notfound') c.bad++;
      else if (st === 'nodoi') c.nodoi++;
      else if (st === 'error') c.error++;
      else if (st === 'pending') c.pending++;
    });
    return c;
  }

  function allSuggestions() {
    return { list: state.suggestions.filter(function (s) { return !dismissed.has(s.key) && (!s.quiet || state.filter === s.category); }) };
  }

  // ================= RENDER VALIDATOR =================
  function renderSummary() {
    var all = allSuggestions();
    var list = all.list;
    $('summary').hidden = false;
    $('sumErr').textContent = list.filter(function (s) { return s.severity === 'error'; }).length;
    $('sumSug').textContent = list.filter(function (s) { return s.severity !== 'error'; }).length;
    var c = metaCounts(metaRows());
    if (!settings.online) $('sumOnl').textContent = 'Mati';
    else if (state.onlineTotal && state.onlineDone < state.onlineTotal) $('sumOnl').textContent = state.onlineDone + '/' + state.onlineTotal;
    else if (c.error && !c.ok) { $('sumOnl').textContent = 'Gagal'; $('sumOnl').title = 'CrossRef tidak dapat dihubungi'; }
    else $('sumOnl').textContent = c.ok + '/' + (c.ok + c.bad + c.error) + (c.bad ? ' !' : '');
    var n = list.length;
    $('tabCount').textContent = n ? (n > 99 ? '99+' : n) : '';
  }

  function renderAll(fromOnline) {
    if (!state.st) return;
    var all = allSuggestions();
    renderSummary();
    var notice = [];
    if (state.st.headingIndex < 0) notice.push('Heading daftar pustaka (mis. "Daftar Pustaka" / "References") tidak ditemukan di paragraf tersendiri — hanya sitasi di teks yang diperiksa.');
    if (state.detect && state.detect.note && $('styleSel').value === 'auto') notice.push(state.detect.note);
    if (state.result && state.result.styleNote) notice.push(state.result.styleNote);
    if (state.result && state.result.failedLines.length) notice.push(state.result.failedLines.length + ' baris daftar pustaka tidak dapat dibaca dan tidak ikut diperiksa.');
    $('notice').hidden = !notice.length; $('notice').innerHTML = notice.map(esc).join('<br>');
    var m = state.managed, mn = $('mgrNotice');
    if (m && m.found) {
      var nMan = state.suggestions.filter(function (x) { return x.managedBy && !dismissed.has(x.key); }).length;
      mn.innerHTML = '<b>Terdeteksi ' + esc(CM.summary(m)) + '.</b> Bagian yang dibuat pengelola sitasi tidak diubah otomatis oleh add-in agar field-nya tidak rusak' +
        (nMan ? ' — ' + nMan + ' saran pada bagian itu hanya ditampilkan, lengkap dengan cara memperbaikinya.' : '.') +
        ' Laporan komentar tetap bisa dibuat.' + (m.codesVisible ? '<br>Kode field sedang ditampilkan — tekan <b>Alt+F9</b> untuk menyembunyikannya.' : '');
      mn.hidden = false;
    } else mn.hidden = true;
    $('reportCta').hidden = !all.list.length;

    var counts = { all: all.list.length };
    all.list.forEach(function (s) { counts[s.category] = (counts[s.category] || 0) + 1; });
    $('filters').hidden = !all.list.length && !fromOnline;
    document.querySelectorAll('#filters .chip').forEach(function (c) {
      var f = c.dataset.filter;
      c.innerHTML = esc(c.textContent.replace(/\s*\d+$/, '')) + (counts[f] ? ' <span class="n">' + counts[f] + '</span>' : '');
      c.classList.toggle('active', f === state.filter);
    });

    var visible = all.list.filter(function (s) { return state.filter === 'all' || s.category === state.filter; });
    visible.sort(function (a, b) {
      var sa = a.severity === 'error' ? 0 : 1, sb = b.severity === 'error' ? 0 : 1;
      if (a.paraIndex == null && b.paraIndex != null) return 1;
      if (b.paraIndex == null && a.paraIndex != null) return -1;
      return (a.paraIndex - b.paraIndex) || ((a.offset || 0) - (b.offset || 0)) || (sa - sb);
    });
    state.visible = visible;
    var applicable = visible.filter(function (s) { return s.canApply && (s.kind === 'replace' || s.kind === 'paragraph' || s.kind === 'italic' || s.kind === 'append'); });
    $('bulkBar').hidden = applicable.length < 2;
    $('bulkText').textContent = applicable.length + ' saran bisa diterapkan otomatis';

    var host = $('cards');
    // simpan panel pencarian yang sedang terbuka agar tidak hilang saat hasil online masuk
    var openSearch = host.querySelector('.search:not([hidden])');
    var openSearchId = openSearch ? openSearch.closest('.card').dataset.id : null;
    if (openSearchId && fromOnline) return;
    host.innerHTML = visible.map(cardHtml).join('');
    $('empty').hidden = visible.length > 0;
    if (!visible.length) {
      $('empty').innerHTML = all.list.length ? 'Tidak ada saran di kategori ini.' :
        '<span class="big">✓</span>Tidak ada masalah sitasi yang terdeteksi.';
    }
  }

  function diffHtml(a, b) {
    return AC.wordDiff(a, b).map(function (op) {
      if (op.op === 'eq') return '<span class="ctx">' + esc(op.text) + '</span>';
      return '<span class="' + (op.op === 'del' ? 'del' : 'ins') + '">' + esc(op.text) + '</span>';
    }).join('');
  }
  function runsHtml(runs) { return runs.map(function (r) { return r.italic ? '<i>' + esc(r.text) + '</i>' : esc(r.text); }).join(''); }

  function cardHtml(s) {
    var cls = 'card sev-' + (s.severity || 'suggestion') + ' cat-' + s.category + (state.openId === s.id ? ' open focus' : '');
    var h = '<article class="' + cls + '" data-id="' + esc(s.id) + '">';
    h += '<div class="card-head" data-act="toggle"><span class="cat">' + esc(CAT_LABEL[s.category] || '') + '</span><span class="card-title">' + esc(s.title) + '</span>' +
      (s.managedBy ? '<span class="mgr" title="Dibuat oleh ' + esc(CM.nameOf(s.managedBy)) + '">' + esc(s.managedBy) + '</span>' : '') +
      '<button class="xbtn card-x" data-act="dismiss" type="button" title="Abaikan — sembunyikan &amp; tidak ikut laporan" aria-label="Abaikan saran ini">×</button></div>';
    if (s.kind === 'replace' && s.original) {
      h += '<div class="diff compact"><span class="' + (s.replacement ? 'del' : 'ctx') + '">' + esc(s.original) + '</span>';
      if (s.replacement) h += '<span class="to">→</span><span class="ins">' + esc(s.replacement) + '</span>';
      h += '</div>';
    } else if ((s.kind === 'paragraph' || s.kind === 'append') && s.replacement) {
      h += '<div class="diff">' + diffHtml(s.compareOriginal || s.original, s.replacement) + '</div>';
    } else if (s.original && s.kind !== 'sort' && s.kind !== 'restyle') {
      h += '<div class="diff ctx">' + esc(s.original.length > 220 ? s.original.slice(0, 220) + '…' : s.original) + '</div>';
    }
    h += '<div class="more">';
    if (s.description) h += '<p class="desc">' + esc(s.description) + '</p>';
    if (s.reasons && s.reasons.length > 1) h += '<ul class="reasons">' + s.reasons.map(function (r) { return '<li>' + esc(r.title) + (r.description ? ' — ' + esc(r.description) : '') + '</li>'; }).join('') + '</ul>';
    if (s.hint) h += '<p class="desc">' + esc(s.hint) + '</p>';
    if (s.kind === 'paragraph' && s.replacementRuns && s.replacementRuns.some(function (r) { return r.italic; })) h += '<p class="desc">Hasil: ' + runsHtml(s.replacementRuns) + '</p>';
    h += '</div>';
    if (s.blockedReason) h += '<div class="blocked' + (s.managedBy ? ' info' : '') + '">' + esc(s.blockedReason) + '</div>';
    h += '<div class="actions">';
    if (s.canApply) h += '<button class="accept" data-act="accept">' + esc(s.actionLabel || 'Terima') + '</button>';
    if (s.paraIndex != null) h += '<button class="text-btn" data-act="locate">Lihat</button>';
    if (s.searchable) h += '<button class="text-btn" data-act="search">Cari online</button>';
    if (s.link) h += '<a class="link" href="' + esc(s.link) + '" target="_blank" rel="noopener">Buka DOI ↗</a>';
    if (s.searchUrl) h += '<a class="link" href="' + esc(s.searchUrl) + '" target="_blank" rel="noopener">Cari manual ↗</a>';
    if (s.sourceUrl) h += '<a class="link" href="' + esc(s.sourceUrl) + '" target="_blank" rel="noopener">Pedoman ↗</a>';
    h += '</div>';
    if (s.searchable) h += searchPanelHtml(s);
    h += '</article>';
    return h;
  }

  // ---------- panel cari referensi untuk sitasi yang belum ada di daftar pustaka ----------
  var STOP = /^(?:yang|dan|di|ke|dari|pada|untuk|dengan|dalam|ini|itu|juga|atau|oleh|sebagai|adalah|akan|telah|bahwa|the|a|an|of|and|in|on|for|to|with|by|is|are|was|were|that|this|as|at|from|also|et|al|menurut|studi|penelitian|terbaru|lain|hal|serupa|relevan|ada|pula|showed|study|studies|research)$/i;
  function searchPanelHtml(s) {
    var m = (s.original || '').match(/^\(?\s*([\p{L}'’ .-]+?)(?:\s+(?:et\s+al\.?|&|and|dan)\b.*?)?,?\s+(\d{4})/u);
    var author = m ? m[1].trim() : '', year = m ? m[2] : '';
    var para = state.st && state.st.paragraphs[s.paraIndex] ? state.st.paragraphs[s.paraIndex].text : '';
    var before = para.slice(Math.max(0, s.offset - 160), s.offset);
    var sentence = before.split(/[.!?]\s/).pop() || '';
    var kw = (sentence.match(/[\p{L}-]{4,}/gu) || []).filter(function (w) { return !STOP.test(w); }).slice(-6).join(' ');
    return '<div class="search" hidden>' +
      '<div class="grid"><input data-f="author" placeholder="Penulis" value="' + esc(author) + '"><input data-f="year" placeholder="Tahun" value="' + esc(year) + '">' +
      '<input class="kw" data-f="kw" placeholder="Kata kunci judul/topik" value="' + esc(kw) + '"></div>' +
      '<div class="actions"><button class="accept" data-act="dosearch">Cari di CrossRef</button></div><div class="cands"></div></div>';
  }

  function doSearch(card, s) {
    var panel = card.querySelector('.search');
    var q = { author: panel.querySelector('[data-f=author]').value.trim(), year: panel.querySelector('[data-f=year]').value.trim(), keywords: panel.querySelector('[data-f=kw]').value.trim() };
    var out = panel.querySelector('.cands');
    out.innerHTML = '<div class="desc"><span class="spin"></span>Mencari…</div>';
    AC.searchCandidates(q).then(function (cands) {
      if (!cands.length) { out.innerHTML = '<div class="desc">Tidak ada hasil. Coba ubah kata kunci atau kosongkan tahun.</div>'; return; }
      panel._cands = cands;
      var mref = CM ? CM.managedReferences(state.managed, state.st) : null;
      if (mref) {
        out.innerHTML = '<div class="blocked info">Daftar pustaka dibuat oleh ' + esc(CM.nameOf(mref.manager)) + ', jadi referensi tidak disisipkan langsung. Tambahkan item ini ke ' + esc(CM.nameOf(mref.manager)) + ' (mis. lewat DOI-nya), lalu sisipkan sitasinya dari ' + esc(CM.nameOf(mref.manager)) + ' — daftar pustaka akan diperbarui otomatis.</div>' +
          cands.map(function (c) {
            return '<div class="cand"><div class="t">' + esc(c.title || '(tanpa judul)') + '</div><div class="m">' + esc([c.authors, c.year, c.container].filter(Boolean).join(' · ')) + '</div>' +
              (c.doi ? '<div class="actions"><span class="fine">DOI: <b>' + esc(c.doi) + '</b></span><a class="link" href="https://doi.org/' + esc(c.doi) + '" target="_blank" rel="noopener">Buka ↗</a></div>' : '') + '</div>';
          }).join('');
        return;
      }
      out.innerHTML = cands.map(function (c, i) {
        var f = AC.formatCrossrefReference(c.item, state.styleId, state.st.refs.length + 1);
        c.formatted = f;
        return '<div class="cand"><div class="t">' + esc(c.title || '(tanpa judul)') + '</div>' +
          '<div class="m">' + esc([c.authors, c.year, c.container].filter(Boolean).join(' · ')) + '</div>' +
          '<div class="preview">' + runsHtml(f.runs) + '</div>' +
          '<div class="actions"><button class="accept" data-act="insertref" data-i="' + i + '">Sisipkan ke daftar pustaka</button>' +
          (c.doi ? '<a class="link" href="https://doi.org/' + esc(c.doi) + '" target="_blank" rel="noopener">DOI ↗</a>' : '') + '</div></div>';
      }).join('');
    }).catch(function (e) { out.innerHTML = '<div class="desc">Pencarian gagal: ' + esc(errMsg(e)) + '</div>'; });
  }

  // ---------- aksi kartu ----------
  function findSuggestion(id) { return (state.visible || []).find(function (s) { return s.id === id; }) || allSuggestions().list.find(function (s) { return s.id === id; }); }

  function accept(s) {
    return freshManaged().then(function () {
      var blocked = managedBlockError(s);
      if (blocked) { renderAll(); throw blocked; }
      return acceptNow(s);
    });
  }
  function acceptNow(s) {
    var opts = { track: settings.track };
    var st = state.st;
    var p;
    if (s.kind === 'sort') p = WB.reorderParagraphs(st.refs.map(function (r) { return r.paraIndex; }), s.order, snapshotOf(st.refs.map(function (r) { return r.paraIndex; })), opts);
    else if (s.kind === 'restyle') {
      var plan = AC.planConversion(st, state.styleId, state.styleId);
      if (plan.error) return Promise.reject(new Error(plan.error));
      p = WB.applyConversion(plan, snapshotOf(planParas(plan)), Object.assign({ hangingIndent: false }, opts));
    } else p = WB.applySuggestion(s, opts);
    state.suppressUntil = Date.now() + 2500;
    return p.then(function () { toast('Diterapkan'); return runCheck({ force: true, silent: true }); });
  }

  function planParas(plan) {
    var set = {};
    plan.edits.forEach(function (e) { set[e.paraIndex] = 1; });
    plan.references.paraIndexes.forEach(function (i) { set[i] = 1; });
    return Object.keys(set).map(Number);
  }

  function onCardClick(ev) {
    var btn = ev.target.closest('[data-act]');
    var card = ev.target.closest('.card');
    if (!card) return;
    var s = findSuggestion(card.dataset.id);
    if (!s) return;
    var act = btn ? btn.dataset.act : 'toggle';
    if (act === 'toggle') {
      state.openId = state.openId === s.id ? null : s.id;
      document.querySelectorAll('.card').forEach(function (c) { var on = c.dataset.id === state.openId; c.classList.toggle('open', on); c.classList.toggle('focus', on); });
      if (state.openId && s.paraIndex != null) WB.select(s).catch(function () {});
      return;
    }
    if (act === 'locate') { WB.select(s).catch(function (e) { setStatus(errMsg(e), 'err'); }); return; }
    if (act === 'dismiss') { dismissed.add(s.key); saveDismissed(); renderAll(); refreshAnnotations(); toast('Diabaikan'); return; }
    if (act === 'accept') {
      card.classList.add('applying');
      accept(s).catch(function (e) { card.classList.remove('applying'); setStatus(errMsg(e), 'err'); });
      return;
    }
    if (act === 'search') { var panel = card.querySelector('.search'); panel.hidden = !panel.hidden; if (!panel.hidden) doSearch(card, s); return; }
    if (act === 'dosearch') { doSearch(card, s); return; }
    if (act === 'insertref') {
      var c = card.querySelector('.search')._cands[+btn.dataset.i];
      var point = AC.insertionPoint(state.st, state.styleId, c.formatted.apaLine);
      var f = state.styleId === 'ieee' ? AC.formatCrossrefReference(c.item, 'ieee', point.number || state.st.refs.length + 1) : c.formatted;
      btn.disabled = true;
      state.suppressUntil = Date.now() + 2500;
      WB.insertReference(point, f.runs, { track: settings.track, headingText: 'Daftar Pustaka' }).then(function () {
        toast('Referensi disisipkan — periksa kembali isinya');
        return runCheck({ force: true, silent: true });
      }).catch(function (e) { btn.disabled = false; setStatus(errMsg(e), 'err'); });
    }
  }

  function acceptAll() {
    var list = (state.visible || []).filter(function (s) { return s.canApply && (s.kind === 'replace' || s.kind === 'paragraph' || s.kind === 'italic' || s.kind === 'append'); });
    if (!list.length) return;
    setStatus('Menerapkan ' + list.length + ' saran…', 'busy');
    freshManaged().then(function () {
      list = list.filter(function (s) { return !managedBlockError(s); });
      state.suppressUntil = Date.now() + 4000;
      return WB.applyMany(list, { track: settings.track });
    }).then(function (r) {
      toast(r.done + ' saran diterapkan' + (r.failed ? ', ' + r.failed + ' dilewati' : ''));
      return runCheck({ force: true });
    }).catch(function (e) { setStatus(errMsg(e), 'err'); });
  }

  // ---------- anotasi di dokumen ----------
  function refreshAnnotations() {
    var old = state.annIds; state.annIds = []; state.annMap = {};
    var clear = WB.clearAnnotations(old);
    if (!settings.underline || !state.st) return clear;
    var items = allSuggestions().list.filter(function (s) { return s.paraIndex != null && s.length > 0; }).slice(0, 250).map(function (s) {
      return { id: s.id, paraIndex: s.paraIndex, offset: s.offset || 0, length: s.length,
        color: s.severity === 'error' ? 'error' : 'suggestion',
        popup: s.canApply && s.kind === 'replace' && s.replacement && s.replacement.length < 120 ? [s.replacement] : null };
    });
    return clear.then(function () { return WB.annotate(items, true); }).then(function (res) {
      if (!res || !res.supported) return;
      state.annMap = res.ids; state.annIds = Object.keys(res.ids);
    }).catch(function () { /* anotasi opsional */ });
  }
  function onAnnotationClicked(annId) {
    var sid = state.annMap[annId]; if (!sid) return;
    showTab('validator');
    state.openId = sid; state.filter = 'all'; renderAll();
    var el = document.querySelector('.card[data-id="' + sid + '"]'); if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' });
  }
  function onAnnotationPopup(annId, action) {
    var sid = state.annMap[annId]; if (!sid) return;
    var s = findSuggestion(sid); if (!s) return;
    if (action === 'Accept' && s.canApply) accept(s).catch(function (e) { setStatus(errMsg(e), 'err'); });
    else if (action === 'Reject') { dismissed.add(s.key); saveDismissed(); renderAll(); }
  }

  // ================= METADATA =================
  var DOI_BADGE = {
    valid: ['DOI ✓', 'ok', 'DOI valid & cocok'], minor: ['DOI ✓', 'ok', 'DOI valid, detail sedikit berbeda'],
    mismatch: ['DOI ≠', 'bad', 'DOI tampaknya milik karya lain'], notfound: ['DOI ?', 'bad', 'DOI tidak ada di CrossRef'],
    nodoi: ['Tanpa DOI', 'warn', 'Tanpa DOI'], notexpected: ['—', 'muted', 'Umumnya tanpa DOI'],
    error: ['Offline', 'muted', 'CrossRef tidak terjangkau'], pending: ['…', 'muted', 'Sedang dicek']
  };
  var SCOPUS_BADGE = { SCOPUS: ['Scopus', 'ok'], PROBABLE_SCOPUS: ['Scopus?', 'ok'], SCOPUS_SOURCE_ONLY: ['Source only', 'warn'], UNKNOWN: ['Scopus –', 'muted'] };

  function renderMeta(fromOnline) {
    if ($('tab-meta').hidden && fromOnline) return;
    var rows = metaRows(), c = metaCounts(rows);
    var yr = state.result ? AC.yearRange(state.result.references, settings.years) : null;
    $('mDoiOk').textContent = settings.online ? c.ok : '–';
    $('mDoiBad').textContent = settings.online ? c.bad : '–';
    $('mNoDoi').textContent = settings.online ? c.nodoi : '–';
    $('mRecent').textContent = yr && yr.percent != null ? yr.percent + '%' : '–';
    $('mRecentLbl').textContent = '≤ ' + settings.years + ' thn';
    $('mRecentLbl').parentNode.title = 'Referensi terbitan ' + (yr ? yr.from + '–' + yr.to : settings.years + ' tahun terakhir');
    var counts = { all: rows.length, issue: 0, nodoi: 0, old: 0, scopus: 0 };
    rows.forEach(function (r) {
      var st = r.rec ? r.rec.status : 'pending';
      if (st === 'mismatch' || st === 'notfound' || st === 'minor') counts.issue++;
      if (st === 'nodoi') counts.nodoi++;
      if (r.old) counts.old++;
      if (r.scopus && /SCOPUS/.test(r.scopus.status) && r.scopus.status !== 'UNKNOWN') counts.scopus++;
    });
    document.querySelectorAll('#mFilters .chip').forEach(function (ch) {
      var f = ch.dataset.mf; ch.classList.toggle('active', f === state.metaFilter);
      ch.innerHTML = esc(ch.textContent.replace(/\s*\d+$/, '')) + (counts[f] ? ' <span class="n">' + counts[f] + '</span>' : '');
    });
    var list = rows.filter(function (r) {
      var st = r.rec ? r.rec.status : 'pending';
      switch (state.metaFilter) {
        case 'issue': return st === 'mismatch' || st === 'notfound' || st === 'minor';
        case 'nodoi': return st === 'nodoi';
        case 'old': return r.old;
        case 'scopus': return !!r.scopus;
        default: return true;
      }
    });
    var host = $('metaList');
    if (fromOnline && host.querySelector('.mcands:not(:empty)')) { return; }
    if (!settings.online && state.metaFilter !== 'old' && state.metaFilter !== 'scopus') {
      host.innerHTML = '<div class="empty">Cek online dimatikan di Pengaturan.</div>'; return;
    }
    host.innerHTML = list.length ? list.map(metaRowHtml).join('') : '<div class="empty">Tidak ada referensi di kategori ini.</div>';
  }

  function metaRowHtml(r) {
    var rec = r.rec || { status: 'pending' }, b = DOI_BADGE[rec.status] || DOI_BADGE.pending;
    var h = '<article class="mrow" data-i="' + r.i + '"><div class="mhead">';
    h += '<span class="tag ' + b[1] + '" title="' + esc(b[2]) + '">' + esc(b[0]) + '</span>';
    var periodical = /^(?:journal-article|conference|book-chapter|magazine-article)$/.test(r.ref.sourceType || '') || !!r.ref.journal && r.ref.sourceType !== 'website' && r.ref.sourceType !== 'book';
    if (r.scopus && (periodical || r.scopus.status !== 'UNKNOWN')) { var sb = SCOPUS_BADGE[r.scopus.status] || SCOPUS_BADGE.UNKNOWN; h += '<span class="tag ' + sb[1] + '">' + esc(sb[0]) + '</span>'; }
    if (r.old) h += '<span class="tag warn" title="Di luar ' + settings.years + ' tahun terakhir">Usang</span>';
    h += '<span class="mlabel">' + esc(r.ref.firstAuthor || '-') + (r.ref.year ? ' (' + esc(r.ref.year) + ')' : '') + '</span></div>';
    h += '<div class="mtitle">' + esc((rec.title || r.ref.title || r.ref.raw).slice(0, 160)) + '</div>';
    if (rec.note && rec.status !== 'valid') h += '<div class="prob-why">' + esc(rec.note) + '</div>';
    if (rec.fields && rec.status !== 'valid') {
      h += '<table class="mcmp"><tr><th></th><th>Naskah</th><th>CrossRef</th></tr>' + rec.fields.map(function (f) {
        return '<tr class="' + (f.ok ? 'fok' : 'fbad') + '"><td>' + esc(f.field) + (f.info ? '' : f.ok ? ' ✓' : ' ✕') + '</td><td>' + esc(f.naskah || '–') + '</td><td>' + esc(f.crossref || '–') + (f.note ? '<div class="fine">' + esc(f.note) + '</div>' : '') + '</td></tr>';
      }).join('') + '</table>';
    }
    if (r.scopus && (periodical || r.scopus.status !== 'UNKNOWN')) h += '<div class="prob-why">' + esc(scopusExplain(r.scopus, r.ref)) + '</div>';
    h += '<div class="actions">';
    if (rec.status === 'nodoi') h += '<button class="accept" data-mact="find">Cari DOI</button>';
    if (rec.status === 'notfound' || rec.status === 'mismatch') h += '<button class="ghost small" data-mact="find">Cari DOI yang benar</button>';
    if (r.paraIndex != null) h += '<button class="text-btn" data-mact="goto">Lihat</button>';
    if (rec.link) h += '<a class="link" href="' + esc(rec.link) + '" target="_blank" rel="noopener">Buka DOI ↗</a>';
    h += '</div><div class="mcands"></div></article>';
    return h;
  }
  function scopusExplain(sc, ref) {
    if (RC && RC.scopusExplain) return RC.scopusExplain(sc, ref);
    var pct = Math.round((sc.confidence || 0) * 100);
    if (sc.status === 'SCOPUS') return sc.method === 'DOI_EXACT' ? 'Dokumen ditemukan lewat DOI yang cocok persis.' : 'Dokumen ditemukan lewat kecocokan metadata ' + pct + '%.';
    if (sc.status === 'PROBABLE_SCOPUS') return 'Metadata cukup mirip (' + pct + '%) dengan satu dokumen, belum cukup pasti.';
    if (sc.status === 'SCOPUS_SOURCE_ONLY') return 'Jurnal "' + ((sc.matchedSource && sc.matchedSource.title) || ref.journal || '-') + '" terindeks Scopus; dokumen ini belum terverifikasi.' + (sc.discontinuedWarning ? ' Perhatian: jurnal ini berstatus "Discontinued by Scopus".' : '');
    if (sc.method === 'JOURNAL_FOUND_YEAR_NOT_COVERED') return 'Jurnal ada di Scopus, tetapi tahun ' + (ref.year || '-') + ' di luar cakupannya (' + ((sc.matchedSource && sc.matchedSource.coverage) || '-') + ').';
    return 'Belum ditemukan bukti di data Scopus yang dimuat (bukan berarti pasti non-Scopus).';
  }

  function onMetaClick(ev) {
    var btn = ev.target.closest('[data-mact]'); if (!btn) return;
    var rowEl = ev.target.closest('.mrow'); var r = metaRows()[+rowEl.dataset.i]; if (!r) return;
    var act = btn.dataset.mact;
    if (act === 'goto') { WB.select({ kind: 'paragraph', paraIndex: r.paraIndex }).catch(function (e) { setStatus(errMsg(e), 'err'); }); return; }
    if (act === 'find') {
      var out = rowEl.querySelector('.mcands');
      out.innerHTML = '<div class="desc"><span class="spin"></span>Mencari di CrossRef…</div>';
      AC.searchDoiCandidates(r.ref, state.styleId).then(function (cands) {
        if (!cands.length) { out.innerHTML = '<div class="desc">Tidak ada kandidat. <a class="link" target="_blank" rel="noopener" href="https://search.crossref.org/?q=' + encodeURIComponent((r.ref.title || '') + ' ' + (r.ref.firstAuthor || '')) + '">Cari manual ↗</a></div>'; return; }
        out._cands = cands;
        out.innerHTML = cands.map(function (c, k) {
          return '<div class="cand' + (c.sure ? ' sure' : '') + '"><div class="t">' + esc(c.title || '(tanpa judul)') + '</div>' +
            '<div class="m">' + esc([c.authors, c.year, c.container].filter(Boolean).join(' · ')) + ' · <b>' + c.score + '%</b>' + (c.sure ? ' · judul, penulis & tahun cocok' : '') + '</div>' +
            (c.score < 50 ? '<div class="prob-why bad-t">Kecocokan rendah — kemungkinan besar bukan karya yang sama.</div>' : '') +
            '<div class="actions"><button class="' + (c.score < 50 ? 'ghost small' : 'accept') + '" data-mact="use" data-k="' + k + '">Pakai DOI ini</button><a class="link" href="https://doi.org/' + esc(c.doi) + '" target="_blank" rel="noopener">' + esc(c.doi) + ' ↗</a></div></div>';
        }).join('');
      }).catch(function (e) { out.innerHTML = '<div class="desc">Pencarian gagal: ' + esc(errMsg(e)) + '</div>'; });
      return;
    }
    if (act === 'use') {
      var cand = rowEl.querySelector('.mcands')._cands[+btn.dataset.k];
      var rec = r.rec || { refIndex: r.refIndex, doi: r.ref.doi };
      var edit = AC.doiEdit(state.st, state.styleId, Object.assign({ refIndex: r.refIndex }, rec), cand.doi);
      if (!edit) return;
      var mp = CM && r.paraIndex != null ? CM.managedPara(state.managed, r.paraIndex) : null;
      if (mp) {
        rowEl.querySelector('.mcands').insertAdjacentHTML('afterbegin', '<div class="blocked info">Referensi ini dibuat oleh ' + esc(CM.nameOf(mp.manager)) + '. Isikan DOI <b>' + esc(cand.doi) + '</b> pada item tersebut di ' + esc(CM.nameOf(mp.manager)) + ', lalu perbarui daftar pustaka (Refresh).</div>');
        return;
      }
      btn.disabled = true;
      state.suppressUntil = Date.now() + 2500;
      WB.applySuggestion(edit, { track: settings.track }).then(function () {
        toast('DOI dipasang'); rowEl.querySelector('.mcands').innerHTML = '';
        return runCheck({ force: true, silent: true });
      }).catch(function (e) { btn.disabled = false; setStatus(errMsg(e), 'err'); });
    }
  }

  // Scopus Source List: dicari dulu di repo add-in, lalu di situs cek-sitasi (data yang sama).
  var SCOPUS_URLS = [['../scopus_sources.json', '../scopus_proceedings.json'],
    ['https://journal23abc-web.github.io/cek-sitasi/scopus_sources.json', 'https://journal23abc-web.github.io/cek-sitasi/scopus_proceedings.json']];
  function loadScopus() {
    if (!state.result) return Promise.resolve(null);
    if (state.scopusDb) { state.scopus = AC.scopusStatuses(state.result.references, state.scopusDb); renderMeta(); return Promise.resolve(state.scopus); }
    if (state.scopusLoading) return state.scopusPromise || Promise.resolve(null);
    if (!window.ScopusMatcher) return Promise.resolve(null);
    state.scopusLoading = true;
    $('scopusStatus').textContent = 'Memuat Scopus Source List (±18 MB, sekali saja)…';
    function getJson(u) { return fetch(u).then(function (r) { return r.ok ? r.json() : null; }).catch(function () { return null; }); }
    function attempt(i) {
      if (i >= SCOPUS_URLS.length) return Promise.resolve(null);
      return Promise.all(SCOPUS_URLS[i].map(getJson)).then(function (d) { return d[0] || d[1] ? d : attempt(i + 1); });
    }
    state.scopusPromise = attempt(0).then(function (d) {
      state.scopusLoading = false;
      if (!d) { $('scopusStatus').textContent = 'Data Scopus tidak dapat dimuat (periksa koneksi).'; return null; }
      var db = new window.ScopusMatcher.ScopusDatabase();
      if (d[0]) db.loadSourceListCompact(d[0]);
      if (d[1]) db.loadProceedingsCompact(d[1]);
      state.scopusDb = db;
      $('scopusStatus').textContent = 'Status Scopus dari Scopus Source List (data publik Elsevier, sama dengan versi web).';
      if (state.result) state.scopus = AC.scopusStatuses(state.result.references, db);
      renderMeta();
      return state.scopus;
    });
    return state.scopusPromise;
  }
  // Status Scopus untuk referensi saat ini (memuat data bila perlu). Selalu resolve.
  function ensureScopus() {
    settings.scopus = true; saveSettings();
    return loadScopus().then(function () {
      if (state.scopusDb && state.result) state.scopus = AC.scopusStatuses(state.result.references, state.scopusDb);
      return state.scopus;
    }).catch(function () { return null; });
  }
  // Tunggu cek DOI CrossRef yang sedang berjalan (maks. ~60 dtk) agar laporan tidak setengah jadi.
  function waitOnline(note) {
    if (!settings.online || !state.onlinePromise || !(state.onlineTotal && state.onlineDone < state.onlineTotal)) return Promise.resolve();
    if (note) setStatus('Menunggu cek DOI selesai (' + state.onlineDone + '/' + state.onlineTotal + ')…', 'busy');
    return Promise.race([state.onlinePromise, new Promise(function (r) { setTimeout(r, 60000); })]).catch(function () {});
  }

  // ================= LAPORAN METADATA =================
  // Data ringkasan semua fitur (dipakai komentar ringkasan di judul naskah).
  function summaryData(parts) {
    var d = { style: STYLE_NAME[state.styleId] || state.styleId };
    if (parts.validator) {
      var list = reportSuggestions();
      d.validator = { errors: list.filter(function (s) { return s.severity === 'error'; }).length, suggestions: list.filter(function (s) { return s.severity !== 'error'; }).length };
    }
    if (parts.meta) {
      if (settings.online) { var c = metaCounts(metaRows()); d.doi = { ok: c.ok, bad: c.bad, nodoi: c.nodoi, pending: c.pending, error: c.error }; }
      var yr = state.result ? AC.yearRange(state.result.references, settings.years) : null;
      if (yr) d.years = { percent: yr.percent, from: yr.from, to: yr.to, out: yr.outRange.length };
      if (state.scopus) {
        var sc = { indexed: 0, unknown: 0, discontinued: 0 };
        state.scopus.forEach(function (x) {
          if (x.discontinuedWarning) sc.discontinued++;
          if (x.status === 'UNKNOWN') { if (RC.isPeriodicalRef(x.ref)) sc.unknown++; } else sc.indexed++;
        });
        d.scopus = sc;
      }
    }
    if (parts.term && state.term && state.term.result) {
      var tl = state.term.result.findings.filter(function (f) { return !isTermDismissed(f.id); });
      d.term = { bad: tl.filter(function (f) { return f.status === 'bad'; }).length, warn: tl.filter(function (f) { return f.status === 'warn'; }).length };
    }
    if (parts.template && state.tpl && state.tpl.result) {
      var live = state.tpl.result.checks.filter(function (c) { return !isTplDismissed(c.id); });
      var total = state.tpl.result.counts.find(function (c) { return c.key === 'total'; });
      d.template = { bad: live.filter(function (c) { return c.status === 'bad'; }).length, warn: live.filter(function (c) { return c.status === 'warn'; }).length,
        ok: live.filter(function (c) { return c.status === 'ok'; }).length, totalWords: total ? total.words : null };
    }
    return d;
  }
  function metaReport() {
    var out = $('metaReportResult'), btn = $('btnMetaReport');
    btn.disabled = true;
    setStatus('Menyiapkan laporan metadata…', 'busy');
    ensureFresh().then(freshManaged).then(function () { return waitOnline(true); }).then(function () {
      return $('mrScopus').checked ? ensureScopus() : null;
    }).then(function () {
      var rep = RC.build(state.st, [], {
        includeYears: $('mrYear').checked, includeDoi: $('mrDoi').checked, includeNoDoi: $('mrNoDoi').checked,
        includeScopus: $('mrScopus').checked, scopusAll: $('mrScopusAll').checked, scopus: state.scopus,
        summary: $('mrSummary').checked ? summaryData({ meta: true }) : null,
        years: settings.years, references: state.result ? state.result.references : [], online: settings.online ? state.online : null,
        styleId: state.styleId, managed: state.managed, prefix: RC.METADATA_PREFIX, rawTexts: state.paras.map(function (p) { return p.text; }) });
      if (!rep.items.length) { out.innerHTML = '<div class="empty">Tidak ada temuan metadata untuk dijadikan komentar.</div>'; setStatus('Tidak ada komentar metadata.'); return; }
      var note = $('mrScopus').checked && !state.scopus ? 'Data Scopus tidak dapat dimuat (periksa koneksi); status Scopus tidak ikut di laporan.' : null;
      return deliverComments(rep, { out: out, note: note, replace: 'metadata', hl: $('mrHl').checked, preview: function (r) { return reportPreviewHtml(r, RC.METADATA_PREFIX, true); }, what: 'komentar metadata' });
    }).catch(function (e) {
      setStatus(errMsg(e), 'err');
      out.insertAdjacentHTML('afterbegin', '<div class="blocked">' + esc(errMsg(e)) + '</div>');
    }).then(function () { btn.disabled = false; });
  }
  function metaReportRemove() {
    setStatus('Menghapus komentar metadata…', 'busy');
    state.suppressUntil = Date.now() + 4000;
    WB.removeReport('metadata').then(function (n) {
      setStatus(n ? n + ' komentar metadata dihapus.' : 'Tidak ada komentar metadata di dokumen ini.');
      $('metaReportResult').innerHTML = '';
    }).catch(function (e) { setStatus(errMsg(e), 'err'); });
  }

  // ================= TAUTAN =================
  // Dua cara: (1) "copy" — mesin link-engine.js versi web pada salinan .docx, dibuka sebagai
  // dokumen baru (tidak butuh bookmark API); (2) "inplace" — langsung di dokumen via Office.js.
  function linkMode() { var r = document.querySelector('input[name=lkMode]:checked'); return r ? r.value : 'copy'; }
  function syncLinkMode() {
    var m = linkMode();
    $('lkCopyOpts').hidden = m !== 'copy'; $('lkInplaceOpts').hidden = m !== 'inplace';
    $('btnLinkPreview').hidden = m !== 'inplace';
    $('btnLinkApply').textContent = m === 'copy' ? 'Buat salinan tertaut' : 'Tautkan sekarang';
    $('linkResult').innerHTML = ''; state.linkPreviewShown = false;
  }
  // Warna tautan sitasi: hex tanpa '#' (default Biru Word 0563C1), atau '' = biarkan seperti aslinya.
  var PRESET_COLORS = { '0563C1': 1, '0000FF': 1 };
  function linkColor() { return settings.linkColor ? String(settings.linkColor).replace('#', '').toUpperCase() : null; }
  function syncColorControls() {
    var c = linkColor();
    $('lkColorPreset').value = !c ? '' : PRESET_COLORS[c] ? c : 'custom';
    if (c) $('lkColor').value = '#' + c;
    $('lkColor').disabled = !c;
    $('lkColorPreview').style.color = c ? '#' + c : '';
    $('lkColorPreview').style.opacity = c ? '1' : '.6';
    $('lkColorPreview').title = c ? 'Contoh tautan sitasi (#' + c + ')' : 'Warna teks sitasi tidak diubah';
  }
  function bindColorControls() {
    $('lkColorPreset').addEventListener('change', function () {
      var v = $('lkColorPreset').value;
      settings.linkColor = v === 'custom' ? $('lkColor').value.replace('#', '').toUpperCase() : v;
      saveSettings(); syncColorControls();
      if (v === 'custom') { try { $('lkColor').click(); } catch (e) { /* abaikan */ } }
    });
    $('lkColor').addEventListener('input', function () { settings.linkColor = $('lkColor').value.replace('#', '').toUpperCase(); saveSettings(); syncColorControls(); });
    syncColorControls();
  }
  function linkOpts() { return { citations: $('lkCit').checked, external: $('lkExt').checked, color: linkColor() }; }
  function copyOpts() {
    return { styleId: state.styleId ? AC.engineStyle(state.styleId) : 'auto', linkScope: $('lkScope').value, linkColor: linkColor(),
      safeMode: $('lkSafe').checked, preserveCitationControls: $('lkPreserve').checked,
      narrowToHighlight: $('lkNarrow').checked, onlyHighlighted: $('lkOnlyHl').checked,
      linkReferenceUrls: $('lkRefUrls').checked, repairExternalLinks: $('lkRepair').checked, linkFiguresTables: $('lkFig').checked };
  }
  function ensureFresh() { return state.st ? runCheck({ silent: true }) : runCheck({ force: true }); }

  function linkPreview() {
    return ensureFresh().then(function () {
      var plan = AC.planLinks(state.st, state.styleId, { external: $('lkExt').checked });
      if (CM) plan = CM.filterLinkPlan(plan, state.managed);
      state.linkPlan = plan;
      var o = linkOpts();
      var h = '<div class="stat-row"><span class="stat"><b>' + (o.citations ? plan.citationLinks.length : 0) + '</b> tautan sitasi</span>' +
        '<span class="stat"><b>' + plan.bookmarks.length + '</b> referensi tujuan</span>' +
        '<span class="stat"><b>' + (o.external ? plan.externalLinks.length : 0) + '</b> DOI/URL</span></div>';
      if (plan.error) h += '<div class="blocked">' + esc(plan.error) + '</div>';
      var ms = plan.managedSkipped;
      if (ms && (ms.citations || ms.bookmarks || ms.external)) {
        h += '<div class="blocked info">' + (ms.citations ? ms.citations + ' sitasi ' : '') + (ms.citations && ms.bookmarks ? 'dan ' : '') + (ms.bookmarks ? ms.bookmarks + ' entri daftar pustaka ' : '') +
          (!ms.citations && !ms.bookmarks ? ms.external + ' DOI/URL ' : '') + 'dibuat oleh ' + esc(CM.nameOf(ms.manager)) + ' dan dilewati agar field-nya tidak rusak. ' +
          'Untuk menautkan semuanya, pakai <b>Salinan tertaut</b> — mesin versi web mempertahankan field Zotero/Mendeley.</div>';
      }
      if (plan.unmatched.length) {
        h += '<div class="h">Tidak ditautkan (' + plan.unmatched.length + ')</div><div class="list">' + plan.unmatched.map(function (u) {
          return '<div class="it warn"><b>' + esc(u.text) + '</b> — ' + esc(u.note || '') + '</div>';
        }).join('') + '</div>';
      }
      if (plan.citationLinks.length && o.citations) {
        h += '<div class="h">Contoh</div><div class="list">' + plan.citationLinks.slice(0, 30).map(function (l) {
          var r = state.st.refs[l.refIndex];
          return '<div class="it"><b>' + esc(l.text) + '</b> → ' + esc(r.line.slice(0, 90)) + (r.line.length > 90 ? '…' : '') + '</div>';
        }).join('') + '</div>';
      }
      $('linkResult').innerHTML = h;
      state.linkPreviewShown = true; state.linkPlanHash = state.lastHash;
      return plan;
    });
  }
  function linkApply() { state.linkPreviewShown = false; return linkMode() === 'copy' ? linkCopy() : linkInplace(); }

  function linkInplace() {
    setStatus('Membuat tautan…', 'busy');
    return freshManaged().then(linkPreview).then(function (plan) {
      if (!plan.citationLinks.length && !plan.externalLinks.length) throw new Error(plan.managedSkipped ? 'Tidak ada yang bisa ditautkan langsung tanpa menyentuh field pengelola sitasi. Gunakan "Salinan tertaut".' : 'Tidak ada sitasi yang bisa ditautkan.');
      var idx = plan.citationLinks.map(function (l) { return l.paraIndex; }).concat(plan.externalLinks.map(function (l) { return l.paraIndex; }), plan.bookmarks.map(function (b) { return b.paraIndex; }));
      state.suppressUntil = Date.now() + 3000;
      return WB.applyLinks(plan, snapshotOf(idx), linkOpts());
    }).then(function (r) {
      setStatus(r.linked + ' tautan dibuat' + (r.missed ? ', ' + r.missed + ' tidak ditemukan di Word' : '') + (r.mode === 'ooxml' ? ' (mode kompatibilitas Word lama)' : '') + '.');
      toast('Tautan dibuat — Ctrl+klik sitasi untuk melompat');
    }).catch(function (e) {
      if (e && e.code === 'LinkUnsupported') {
        // Beralih otomatis ke cara salinan, yang tidak memerlukan bookmark API.
        var r = document.querySelector('input[name=lkMode][value=copy]'); r.checked = true; syncLinkMode();
        $('linkResult').innerHTML = '<div class="blocked">' + esc(e.message) + ' Dokumen tidak diubah. Gunakan <b>Salinan tertaut</b> (sudah dipilih) — klik "Buat salinan tertaut".</div>';
        setStatus('Beralih ke cara salinan tertaut.', 'err'); return;
      }
      setStatus(errMsg(e), 'err');
    });
  }

  function linkCopy() {
    var out = $('linkResult');
    if (!WB.canReadFile || !WB.canReadFile()) { out.innerHTML = '<div class="blocked">Word versi ini tidak mengizinkan add-in membaca file dokumen. Gunakan <a href="' + WEB_LINKER + '" target="_blank" rel="noopener">Tautkan Sitasi versi web</a>.</div>'; return Promise.resolve(); }
    $('btnLinkApply').disabled = true;
    setStatus('Membaca dokumen…', 'busy');
    return ensureFresh().then(function () { return WB.readDocxFile(); }).then(function (bytes) {
      setStatus('Menautkan dengan mesin cek-sitasi…', 'busy');
      return window.DocxLinker.linkDocxBuffer(bytes, copyOpts());
    }).then(function (o) {
      var sum = window.DocxLinker.summarize(o.result);
      out.innerHTML = linkReportHtml(sum, o.result);
      setStatus('Membuka salinan tertaut…', 'busy');
      return WB.openNewDocument(o.base64).then(function () {
        setStatus('Salinan tertaut dibuka di jendela baru — simpan dengan nama baru.');
        out.insertAdjacentHTML('afterbegin', '<div class="verified">Salinan tertaut sudah dibuka di jendela Word baru. Simpan dengan nama baru (mis. <i>naskah-tertaut.docx</i>). Naskah ini tidak diubah.</div>');
      }, function (err) {
        state.lastLinkedBase64 = o.base64;
        setStatus('Word tidak bisa membuka dokumen baru otomatis.', 'err');
        out.insertAdjacentHTML('afterbegin', '<div class="blocked">Word menolak membuka dokumen baru (' + esc(errMsg(err)) + '). <button class="ghost small" id="btnDlLinked" type="button">Unduh .docx tertaut</button></div>');
      });
    }).catch(function (e) {
      setStatus(errMsg(e), 'err');
      out.innerHTML = '<div class="blocked">' + esc(errMsg(e)) + '</div>';
    }).then(function () { $('btnLinkApply').disabled = false; });
  }

  function linkReportHtml(s, result) {
    var h = '<div class="conv-summary">Gaya: <b>' + esc(s.style) + '</b> · ' + s.references + ' referensi</div>';
    h += '<div class="stat-row"><span class="stat"><b>' + s.linked + '</b> sitasi tertaut</span>' +
      '<span class="stat"><b>' + s.unmatched + '</b> tidak cocok</span>' +
      (s.review ? '<span class="stat"><b>' + s.review + '</b> perlu ditinjau</span>' : '') +
      (s.alreadyLinked ? '<span class="stat"><b>' + s.alreadyLinked + '</b> sudah tertaut</span>' : '') +
      (s.urls ? '<span class="stat"><b>' + s.urls + '</b> URL referensi</span>' : '') +
      (s.repaired ? '<span class="stat"><b>' + s.repaired + '</b> target URL diperbaiki</span>' : '') +
      (s.figuresLinked || s.captions ? '<span class="stat"><b>' + s.figuresLinked + '</b> Figure/Table (' + s.captions + ' caption)</span>' : '') +
      (s.protectedControls ? '<span class="stat"><b>' + s.protectedControls + '</b> field sitasi dilindungi</span>' : '') + '</div>';
    var un = result.unmatched || [];
    if (un.length) {
      h += '<div class="h">Tidak ditautkan (' + un.length + ')</div><div class="list">' + un.slice(0, 40).map(function (u) {
        var t = typeof u === 'string' ? u : (u.raw || u.text || u.citation || JSON.stringify(u));
        var why = typeof u === 'object' ? (u.reason || u.note || '') : '';
        return '<div class="it warn"><b>' + esc(t) + '</b>' + (why ? ' — ' + esc(why) : '') + '</div>';
      }).join('') + '</div>';
    }
    return h;
  }
  function downloadLinked() {
    if (!state.lastLinkedBase64) return;
    var bin = atob(state.lastLinkedBase64), arr = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    var url = URL.createObjectURL(new Blob([arr], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
    var a = document.createElement('a'); a.href = url; a.download = 'naskah-tertaut.docx'; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 3000);
  }
  var WEB_LINKER = 'https://journal23abc-web.github.io/cek-sitasi/link-upload.html';

  function unlink() {
    setStatus('Menghapus tautan…', 'busy');
    state.suppressUntil = Date.now() + 3000;
    WB.removeLinks().then(function (r) { setStatus(r.removed + ' tautan sitasi & ' + r.bookmarks + ' bookmark dihapus.'); })
      .catch(function (e) { setStatus(errMsg(e), 'err'); });
  }

  // ================= KONVERSI =================
  function syncConvertTab() {
    var from = state.styleId || 'apa7';
    $('cvFrom').textContent = STYLE_NAME[from];
    if ($('cvTo').value === from) $('cvTo').value = from === 'apa7' ? 'ieee' : 'apa7';
    // Harvard umum ⇄ Emerald adalah konversi yang sah (hanya bentuk daftar pustaka yang berubah).
  }
  function convPreview() {
    $('btnConvApply').disabled = true;
    var out = $('convResult');
    return ensureFresh().then(function () {
      syncConvertTab();
      var source = state.styleId, target = $('cvTo').value;
      var st = state.st;
      var meta = Promise.resolve(null);
      if ($('cvEnrich').checked && st.refs.length) {
        out.innerHTML = '<div class="desc">Melengkapi data dari CrossRef…</div><div class="progress"><div id="cvProg"></div></div>';
        meta = AC.buildEnrichmentMetadata(st, source, typeof fetch !== 'undefined' ? cachedFetch : null, function (d, t) { var b = $('cvProg'); if (b) b.style.width = Math.round(d / t * 100) + '%'; }).catch(function () { return null; });
      }
      return meta.then(function (metadata) {
        if (st !== state.st) throw new Error('Dokumen berubah saat pratinjau dibuat. Ulangi.');
        var plan = AC.planConversion(st, source, target, { metadata: metadata });
        if (CM) plan = CM.guardConversion(plan, state.managed, st);
        if (plan.error) { out.innerHTML = '<div class="blocked">' + esc(plan.error) + '</div>' + (plan.failedRefs && plan.failedRefs.length ? problemList(plan.failedRefs.map(failedItem)) : ''); return; }
        plan.enriched = metadata ? metadata.entries.length : 0;
        state.convPlan = plan; state.convSnapshot = snapshotOf(planParas(plan)); state.convStale = false;
        renderConvPlan(plan);
        $('btnConvApply').disabled = !!plan.managedBlock || !(plan.edits.length || plan.references.lines.length) || source === target && !plan.edits.length;
      });
    }).catch(function (e) { out.innerHTML = '<div class="blocked">' + esc(errMsg(e)) + '</div>'; });
  }
  // Item daftar "Perlu perhatian" — selalu menyebut entri, alasannya, dan tombol Lihat.
  function failedItem(f) {
    return { badge: 'Tidak terbaca', tone: 'bad', text: f.text, reason: f.reason + '. Entri ini tidak diubah dan akan disorot kuning.', para: f.paraIndex };
  }
  function problemList(items) {
    return '<div class="list problems">' + items.map(function (it) {
      var loc = it.para != null ? ' data-para="' + it.para + '"' + (it.orig ? ' data-orig="' + esc(it.orig) + '" data-occ="' + (it.occ || 0) + '"' : '') : '';
      return '<div class="it prob ' + it.tone + '"><div class="prob-head"><span class="tag ' + it.tone + '">' + esc(it.badge) + '</span>' +
        (it.para != null ? '<button class="ghost small" data-act="goto"' + loc + '>Lihat</button>' : '') + '</div>' +
        '<div class="prob-text">' + esc(it.text.length > 180 ? it.text.slice(0, 180) + '…' : it.text) + '</div>' +
        '<div class="prob-why">' + esc(it.reason) + '</div></div>';
    }).join('') + '</div>';
  }
  function renderConvPlan(plan) {
    var c = plan.counts, L = plan.references.lines;
    var problems = [];
    (plan.failedRefs || []).forEach(function (f) { problems.push(failedItem(f)); });
    L.filter(function (l) { return l.status === 'risky'; }).forEach(function (l) {
      problems.push({ badge: 'Gagal dibaca dengan benar', tone: 'bad', text: l.original, para: l.paraIndex,
        reason: 'Nama penulis "' + l.lostNames.join(', ') + '" hilang saat dibaca, jadi entri ini TIDAK dikonversi (teks asli dipertahankan & disorot kuning). Biasanya karena format penulisnya campuran.' });
    });
    plan.unmatched.forEach(function (u) {
      problems.push({ badge: u.crossFamily ? 'Gaya campuran' : 'Sitasi tak cocok', tone: 'warn', text: u.raw, para: u.paraIndex, orig: u.raw, occ: u.occurrence,
        reason: (u.note || '') + ' Sitasi ini dibiarkan seperti aslinya.' });
    });
    L.filter(function (l) { return l.status === 'review'; }).forEach(function (l) {
      problems.push({ badge: 'Perlu dicek', tone: 'warn', text: l.original, para: l.paraIndex,
        reason: l.notes.filter(function (n) { return !/Singkatan jurnal dibentuk|Pastikan jenis sumber/.test(n); }).join(' ') + ' Entri tetap dikonversi.' });
    });
    if (plan.skippedEdits) problems.push({ badge: 'Dilewati', tone: 'warn', text: plan.skippedEdits + ' sitasi', reason: 'Sitasi melintasi batas paragraf sehingga tidak bisa diganti otomatis.' });

    var h = '';
    if (plan.styleNote) h += '<div class="blocked info">' + esc(plan.styleNote) + '</div>';
    if (plan.managedBlock) h += '<div class="blocked info">' + esc(plan.managedBlock.message) + '</div>';
    else if (plan.managedNote) h += '<div class="blocked info">' + esc(plan.managedNote) + '</div>';
    h += '<div class="conv-summary"><b>' + c.converted + ' dari ' + c.total + '</b> referensi ' + (plan.managedBlock ? 'bisa dikonversi oleh pengelola sitasinya' : 'siap dikonversi') +
      (c.review ? ' · <span class="warn-t">' + c.review + ' perlu dicek</span>' : '') +
      (c.risky + c.failed ? ' · <span class="bad-t">' + (c.risky + c.failed) + ' tidak dikonversi</span>' : '') + '</div>';
    h += '<div class="stat-row"><span class="stat"><b>' + plan.edits.length + '</b> sitasi diubah</span>' +
      (plan.unmatched.length ? '<span class="stat"><b>' + plan.unmatched.length + '</b> sitasi tak cocok</span>' : '') +
      (plan.enriched ? '<span class="stat"><b>' + plan.enriched + '</b> dilengkapi CrossRef</span>' : '') + '</div>';
    if (problems.length) h += '<div class="h">Perlu perhatian (' + problems.length + ')</div>' + problemList(problems);
    else h += '<div class="verified">Semua referensi dan sitasi bisa dikonversi.</div>';
    if (plan.edits.length) {
      h += '<details class="sect"><summary class="h">Sitasi dalam teks (' + plan.edits.length + ')</summary><div class="list">' + plan.edits.map(function (e) {
        return '<div class="it"><span class="del">' + esc(e.original) + '</span> <span class="to">→</span> <span class="ins">' + esc(e.replacement) + '</span></div>';
      }).join('') + '</div></details>';
    }
    var STAT = { ok: ['✓', 'Siap'], review: ['!', 'Perlu dicek'], risky: ['✕', 'Tidak dikonversi'] };
    h += '<details class="sect" open><summary class="h">Daftar pustaka ' + STYLE_NAME[plan.target] + ' (' + L.length + ')</summary><div class="list">' + L.map(function (l) {
      var st = STAT[l.status];
      return '<div class="it ref-' + l.status + '"><span class="dot ' + l.status + '" title="' + st[1] + '">' + st[0] + '</span> ' + runsHtml(l.runs) +
        (l.wasCited ? '' : ' <em class="ctx">(tidak disitasi)</em>') +
        (l.enriched.length ? '<div class="enr">Dilengkapi CrossRef: ' + esc(l.enriched.join(', ')) + ' — cek di situs penerbit bila ragu.</div>' : '') + '</div>';
    }).join('') + (plan.failedRefs || []).map(function (f) {
      return '<div class="it ref-risky"><span class="dot risky" title="Tidak terbaca">✕</span> <span class="ctx">' + esc(f.text) + '</span></div>';
    }).join('') + '</div></details>';
    $('convResult').innerHTML = h;
  }
  function convApply() {
    var plan = state.convPlan; if (!plan || plan.managedBlock) return;
    $('btnConvApply').disabled = true;
    setStatus('Menerapkan konversi…', 'busy');
    freshManaged().then(function () {
      var again = CM ? CM.guardConversion(plan, state.managed, state.st) : plan;
      if (again.managedBlock) throw new Error(again.managedBlock.message);
      plan = again;
      state.suppressUntil = Date.now() + 5000;
      return WB.applyConversion(plan, state.convSnapshot, { track: settings.track, hangingIndent: $('cvHang').checked });
    }).then(function (r) {
      toast('Konversi ke ' + STYLE_NAME[plan.target] + ' selesai');
      $('styleSel').value = plan.target;
      state.convPlan = null;
      var notConv = plan.counts.risky + plan.counts.failed;
      $('convResult').innerHTML = '<div class="verified">' + r.applied + ' sitasi dan ' + (plan.references.lines.length - plan.counts.risky) + ' referensi dikonversi ke ' + STYLE_NAME[plan.target] + '.' +
        (r.skipped ? ' ' + r.skipped + ' sitasi dilewati.' : '') + '</div>' +
        (notConv ? '<div class="blocked">' + notConv + ' referensi tidak dikonversi dan disorot kuning di dokumen. Perbaiki penulisannya, lalu jalankan konversi lagi — tab Validator menunjukkan entri yang masih bermasalah.</div>' : '');
      return runCheck({ force: true }).then(function () { if ($('cvLink').checked) return linkApply(); });
    }).catch(function (e) { setStatus(errMsg(e), 'err'); $('btnConvApply').disabled = false; });
  }

  // ================= CEK TEMPLATE =================
  // Hasil yang "Diabaikan" tidak ikut laporan komentar & badge; diingat per naskah (judul).
  var TPL_DISMISS_KEY = 'cekSitasi.tplDismissed.v1';
  var tplDismissed = new Set();
  try { (JSON.parse(localStorage.getItem(TPL_DISMISS_KEY) || '[]')).forEach(function (k) { tplDismissed.add(k); }); } catch (e) { /* abaikan */ }
  function saveTplDismissed() { try { localStorage.setItem(TPL_DISMISS_KEY, JSON.stringify(Array.from(tplDismissed).slice(-800))); } catch (e) { /* abaikan */ } }
  function tplDocKey() { var r = state.tpl && state.tpl.result; return r && r.title ? TC.fold(r.title.text).toLowerCase().slice(0, 80) : 'naskah'; }
  function tplKey(id) { return tplDocKey() + '§' + id; }
  function isTplDismissed(id) { return tplDismissed.has(tplKey(id)); }

  function tplRules() {
    var r = TC.defaultRules(), saved = settings.tplRules || {};
    // Aturan lama (sebelum 2026.12.16) menyimpan history.maxMonths = 3 sebagai batas MAKSIMAL. Aturan
    // sekarang: Received → Accepted MINIMAL 3 bulan, maksimal kosong. Simpanan lama tanpa minMonths dibuang.
    if (saved.history && !('minMonths' in saved.history)) {
      saved = Object.assign({}, saved);
      saved.history = Object.assign({}, saved.history); delete saved.history.maxMonths;
    }
    Object.keys(saved).forEach(function (k) { r[k] = saved[k] && typeof saved[k] === 'object' ? Object.assign({}, r[k], saved[k]) : saved[k]; });
    return r;
  }
  function syncTplRuleInputs() {
    var r = tplRules();
    document.querySelectorAll('#tplRulesBox [data-rule]').forEach(function (el) {
      var path = el.dataset.rule.split('.'), v = path.length > 1 ? (r[path[0]] || {})[path[1]] : r[path[0]];
      if (el.type === 'checkbox') el.checked = v !== false; else el.value = v == null ? '' : v;
    });
  }
  function bindTplRules() {
    syncTplRuleInputs();
    document.querySelectorAll('#tplRulesBox [data-rule]').forEach(function (el) {
      el.addEventListener('change', function () {
        var r = tplRules(), path = el.dataset.rule.split('.');
        var v = el.type === 'checkbox' ? el.checked : (el.value === '' ? null : Math.max(0, parseInt(el.value, 10) || 0));
        if (path.length > 1) { r[path[0]] = Object.assign({}, r[path[0]]); r[path[0]][path[1]] = v; } else r[path[0]] = v;
        settings.tplRules = r; saveSettings();
        reanalyzeTemplate();
      });
    });
    $('btnTplDefaults').addEventListener('click', function () { settings.tplRules = null; saveSettings(); syncTplRuleInputs(); reanalyzeTemplate(); });
  }

  // Indeks paragraf model (OOXML) → indeks paragraf Word, dicocokkan lewat teks.
  function modelToWord(modelBody, wordParas) {
    var wt = wordParas.map(function (p) { return p.text; }), mt = modelBody.map(function (p) { return p.text; });
    var map = {};
    if (CM) CM.alignTexts(wt, mt).forEach(function (j, i) { if (j >= 0) map[j] = i; });
    else if (wt.length === mt.length) mt.forEach(function (x, i) { map[i] = i; });
    return map;
  }

  function runTemplate(opts) {
    var o = opts && opts.type === undefined ? opts : {}; // dipanggil juga sebagai handler klik
    if (state.tplBusy) return state.tplPromise || Promise.resolve();
    if (!TC || !DR) return Promise.resolve();
    state.tplBusy = true;
    $('btnTplRun').disabled = true;
    if (!o.silent) setStatus('Membaca dokumen untuk cek template…', 'busy');
    return state.tplPromise = Promise.all([WB.readParagraphs(), WB.readTemplateParts(), WB.pageCount ? WB.pageCount() : Promise.resolve(null)]).then(function (x) {
      var model = DR.read(x[1].parts);
      state.tpl = { model: model, wordParas: x[0], map: modelToWord(model.body, x[0]), pages: x[2], source: x[1].source, at: new Date(), hash: hashParas(x[0]) };
      reanalyzeTemplate();
      if (!o.silent) setStatus('Cek template selesai.');
    }).catch(function (e) {
      setStatus('Cek template gagal: ' + errMsg(e), 'err');
      $('tplResult').innerHTML = '<div class="blocked">' + esc(errMsg(e)) + '</div>';
    }).then(function () { state.tplBusy = false; $('btnTplRun').disabled = false; });
  }
  function reanalyzeTemplate() {
    if (!state.tpl) return;
    state.tpl.result = TC.analyze(state.tpl.model, { rules: tplRules(), pages: state.tpl.pages });
    renderTemplate();
  }

  var ST_ICON = { ok: '✓', bad: '!', warn: '!', info: 'i' };
  function stIcon(st) { return '<span class="st-icon ' + st + '" aria-label="' + st + '">' + ST_ICON[st] + '</span>'; }
  var PAGE_SRC = {
    layout: 'Jumlah halaman dari tata letak Word saat ini.',
    file: 'Jumlah halaman dari statistik dokumen yang dicatat Word. Bila baru saja menyunting, simpan dokumen lalu periksa lagi.',
    estimate: 'Jumlah halaman diperkirakan dari penanda halaman terakhir yang disimpan Word — cocokkan dengan nomor halaman terakhir di dokumen.'
  };

  function renderTemplate() {
    var t = state.tpl, r = t && t.result;
    if (!r) return;
    $('tplSummary').hidden = false;
    $('tplReportBox').hidden = false;
    var total = r.counts.find(function (c) { return c.key === 'total'; }), abs = r.counts.find(function (c) { return c.key === 'abstract'; });
    $('tplTotal').textContent = total ? total.words.toLocaleString('id-ID') : '–';
    $('tplPages').textContent = r.pages.count ? r.pages.start + '–' + r.pages.end : '–';
    $('tplPagesLbl').textContent = r.pages.count ? r.pages.count + ' halaman' : 'Halaman';
    $('tplAbs').textContent = abs && abs.words != null ? abs.words : '–';
    $('tplKw').textContent = r.keywords ? r.keywords.items.length : '–';
    $('tplWhen').textContent = 'Diperiksa ' + t.at.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
    var live = r.checks.filter(function (c) { return !isTplDismissed(c.id); });
    var nBad = live.filter(function (c) { return c.status === 'bad'; }).length, nWarn = live.filter(function (c) { return c.status === 'warn'; }).length;
    $('tplCount').textContent = nBad + nWarn ? nBad + nWarn : '';
    $('tplCount').classList.toggle('soft', !nBad);
    var nDis = r.checks.filter(function (c) { return isTplDismissed(c.id); }).length;

    var h = nDis ? '<div class="dismiss-bar">' + nDis + ' hasil diabaikan — tidak ikut laporan komentar. <button class="ghost-link" data-trestore="all" type="button">Tampilkan semua lagi</button></div>' : '';
    h += '<div class="group-h">Jumlah kata</div><table class="wc-tbl"><thead><tr><th>Bagian</th><th style="text-align:right">Kata</th><th>Batas</th><th></th></tr></thead><tbody>';
    r.counts.forEach(function (c) {
      var chk = r.checks.find(function (x) { return x.id === 'words:' + c.key; }) || { status: 'info' };
      var sub = c.state === 'missing' ? 'tidak ditemukan' : c.combined ? c.combined : c.key === 'total' ? (c.textboxes || c.footnotes || c.endnotes ? 'badan ' + c.main + (c.textboxes ? ' + kotak teks ' + c.textboxes : '') + (c.footnotes ? ' + cat. kaki ' + c.footnotes : '') + (c.endnotes ? ' + cat. akhir ' + c.endnotes : '') : 'tanpa header & footer') : c.tableWords ? 'termasuk ' + c.tableWords + ' kata di tabel' : '';
      var gap = c.state === 'low' ? ' (−' + (r.rules[c.key].min - c.words) + ')' : c.state === 'high' ? ' (+' + (c.words - r.rules[c.key].max) + ')' : '';
      var dis = isTplDismissed('words:' + c.key);
      h += '<tr class="st-' + chk.status + (c.location ? ' clickable' : '') + (dis ? ' dismissed' : '') + '"' + (c.location ? ' data-loc="' + esc(JSON.stringify(c.location)) + '"' : '') + '>' +
        '<td>' + stIcon(chk.status) + esc(c.label.replace(/ and /, ' & ')) + (sub ? '<span class="sub">' + esc(sub) + '</span>' : '') + (dis ? '<span class="sub">diabaikan</span>' : '') + '</td>' +
        '<td class="n">' + (c.words == null ? '–' : c.words.toLocaleString('id-ID')) + esc(gap) + '</td><td class="lim">' + esc(c.limit || '—') + '</td>' +
        '<td class="x">' + (dis ? '<button class="xbtn" data-trestore="words:' + esc(c.key) + '" type="button" title="Tampilkan lagi & ikutkan di laporan" aria-label="Tampilkan lagi ' + esc(c.label) + '">↺</button>'
          : '<button class="xbtn" data-tdismiss="words:' + esc(c.key) + '" type="button" title="Abaikan — tidak ikut laporan komentar" aria-label="Abaikan ' + esc(c.label) + '">×</button>') + '</td></tr>';
    });
    h += '</tbody></table>';
    var others = r.sections.filter(function (s) { return ['introduction', 'method', 'results_discussion', 'results', 'discussion', 'conclusion', 'references'].indexOf(s.key) < 0; });
    if (others.length) h += '<details class="fold inner"><summary>Bagian lain (' + others.length + ')</summary><div class="fold-body"><div class="list">' + others.map(function (s) { return '<div class="it">' + esc(s.heading) + ' — <b>' + s.words.toLocaleString('id-ID') + '</b> kata</div>'; }).join('') + '</div></div></details>';

    var citeNote = r.howToCite ? 'Ditemukan di ' + storyName(r.howToCite.story, r) + '. ' + (r.pages.count ? (PAGE_SRC[r.pages.source] || '') : '') + (r.pages.restarts ? ' Ada bagian lain yang memulai ulang penomoran halaman — periksa manual.' : '') : '';
    h += tplGroup('How to cite', r.checks.filter(function (c) { return c.group === 'cite'; }), citeNote);
    h += tplGroup('Halaman judul', r.checks.filter(function (c) { return c.group === 'front'; }), '');
    h += tplGroup('Article history', r.checks.filter(function (c) { return c.group === 'history'; }), '');
    h += tplGroup('Header & footer', r.checks.filter(function (c) { return c.group === 'hf'; }), '');
    h += tplGroup('Kata kunci', r.checks.filter(function (c) { return c.group === 'keywords'; }), '');
    if (t.source === 'ooxml') h += '<p class="fine">Word ini tidak mengizinkan add-in membaca file utuh, jadi data dibaca lewat Office.js (catatan kaki mungkin tidak ikut total).</p>';
    $('tplResult').innerHTML = h;
  }
  function storyName(story, r) {
    if (story === 'body') { var bp = r.howToCite && state.tpl.model.body[r.howToCite.index]; return bp && bp.cell ? 'tabel halaman pertama' : 'badan naskah'; }
    if (/footer:first/.test(story)) return 'footer halaman pertama';
    if (/header:first/.test(story)) return 'header halaman pertama';
    if (/footer/.test(story)) return 'footer';
    if (/header/.test(story)) return 'header';
    return 'kotak teks';
  }
  function diffHtmlTpl(diff) {
    return diff.map(function (d) {
      if (d.op === 'eq') return '<span class="ctx">' + esc(d.text) + '</span>';
      if (d.op === 'case') return '<span class="case" title="tertulis: ' + esc(d.was) + '">' + esc(d.text) + '</span>';
      return '<span class="' + (d.op === 'del' ? 'del' : 'ins') + '">' + esc(d.text) + '</span>';
    }).join(' ');
  }
  // Kelompok hasil: temuan (bermasalah) tampil sebagai kartu; yang sudah sesuai & yang diabaikan
  // diringkas satu baris supaya panel tidak menumpuk.
  function tplGroup(label, checks, note) {
    if (!checks.length) return '';
    var issues = checks.filter(function (c) { return (c.status === 'bad' || c.status === 'warn') && !isTplDismissed(c.id); });
    var fine = checks.filter(function (c) { return !(c.status === 'bad' || c.status === 'warn') && !isTplDismissed(c.id); });
    var dis = checks.filter(function (c) { return isTplDismissed(c.id); });
    var badge = issues.length ? '<span class="gcount bad">' + issues.length + ' perlu dicek</span>' : '<span class="gcount ok">sesuai</span>';
    var h = '<section class="tgroup"><div class="group-h">' + esc(label) + badge + '</div>';
    if (note) h += '<div class="src-note">' + esc(note) + '</div>';
    if (issues.length) h += '<div class="cards">' + issues.map(tplCard).join('') + '</div>';
    if (fine.length || dis.length) {
      h += '<div class="ok-list">' + fine.map(function (c) {
        return '<div class="ok-row" data-tid="' + esc(c.id) + '">' + stIcon(c.status) + '<span class="ok-t">' + esc(c.title) + '</span>' +
          (c.location ? '<button class="text-btn" data-tact="locate" type="button">Lihat</button>' : '') + '</div>';
      }).join('') + dis.map(function (c) {
        return '<div class="ok-row dismissed" data-tid="' + esc(c.id) + '">' + stIcon(c.status) + '<span class="ok-t">' + esc(c.title) + ' <em>(diabaikan)</em></span>' +
          '<button class="text-btn" data-trestore="' + esc(c.id) + '" type="button">Tampilkan</button></div>';
      }).join('') + '</div>';
    }
    return h + '</section>';
  }
  function tplCard(c) {
    var h = '<article class="card tpl-card sev-' + (c.status === 'bad' ? 'error' : c.status) + '" data-tid="' + esc(c.id) + '">';
    h += '<div class="card-head">' + stIcon(c.status) + '<span class="card-title">' + esc(c.title) + '</span>' +
      '<button class="xbtn card-x" data-tdismiss="' + esc(c.id) + '" type="button" title="Abaikan — tidak ikut laporan komentar" aria-label="Abaikan hasil ini">×</button></div>';
    if (c.id === 'cite:title' && c.diff) {
      h += '<div class="tdiff"><span class="lbl">How to cite → seharusnya (judul naskah)</span>' + diffHtmlTpl(c.diff) + '</div>';
    }
    if (c.detail) h += '<p class="desc">' + esc(c.detail) + '</p>';
    if (c.id === 'kw' && c.status === 'bad') h += '<ol class="kw-list">' + c.sorted.map(function (k, i) { return '<li' + (c.items[i] !== k ? ' class="moved"' : '') + '>' + esc(k) + '</li>'; }).join('') + '</ol>';
    if (c.fix || c.location) {
      h += '<div class="actions">';
      if (c.fix) h += '<button class="accept" data-tact="fix" type="button">' + esc(c.fix.label) + '</button>';
      if (c.location) h += '<button class="text-btn" data-tact="locate" type="button">Lihat</button>';
      h += '</div>';
    }
    return h + '</article>';
  }
  function wordLoc(loc) {
    if (!loc) return null;
    if (loc.story && loc.story !== 'body') return loc;
    var wi = state.tpl.map[loc.index];
    return wi == null ? null : { story: 'body', paraIndex: wi, text: loc.text };
  }
  function onTplClick(e) {
    var dz = e.target.closest('[data-tdismiss],[data-trestore]');
    if (dz && state.tpl) {
      if (dz.dataset.tdismiss) { tplDismissed.add(tplKey(dz.dataset.tdismiss)); toast('Diabaikan — tidak ikut laporan'); }
      else if (dz.dataset.trestore === 'all') { var pre = tplDocKey() + '§'; Array.from(tplDismissed).forEach(function (k) { if (k.indexOf(pre) === 0) tplDismissed.delete(k); }); }
      else tplDismissed.delete(tplKey(dz.dataset.trestore));
      saveTplDismissed(); renderTemplate();
      return;
    }
    var row = e.target.closest('tr[data-loc]');
    if (row) { var l = wordLoc(JSON.parse(row.dataset.loc)); if (l) WB.selectStory(l).catch(function (err) { setStatus(errMsg(err), 'err'); }); return; }
    var btn = e.target.closest('[data-tact]'); if (!btn || !state.tpl) return;
    var c = state.tpl.result.checks.find(function (x) { return x.id === btn.closest('[data-tid]').dataset.tid; }); if (!c) return;
    if (btn.dataset.tact === 'locate') {
      var loc = wordLoc(c.location);
      if (!loc) { setStatus('Lokasinya tidak ditemukan lagi — klik "Periksa template".', 'err'); return; }
      WB.selectStory(loc).catch(function (err) { setStatus(errMsg(err), 'err'); });
      return;
    }
    var fix = c.fix, model = state.tpl.model, payload;
    if (fix.kind === 'keywords') {
      payload = { kind: 'keywords', items: fix.items.map(function (it, i) {
        return { paraIndex: state.tpl.map[it.index], text: it.text, next: fix.sorted[i], occurrence: Math.max(0, AC.occurrenceIndex(model.body[it.index].text, it.text, it.offset, false)) };
      }).filter(function (x, i) { return x.text !== fix.sorted[i]; }) };
      if (payload.items.some(function (x) { return x.paraIndex == null; })) { setStatus('Paragraf kata kunci tidak ditemukan lagi — klik "Periksa template".', 'err'); return; }
    } else {
      payload = { story: fix.story, stories: fix.stories || null, paraIndex: fix.story === 'body' ? state.tpl.map[fix.index] : null, find: fix.find, replace: fix.replace };
      if (fix.story === 'body' && payload.paraIndex == null) { setStatus('Paragraf How to cite tidak ditemukan lagi — klik "Periksa template".', 'err'); return; }
    }
    btn.disabled = true;
    state.suppressUntil = Date.now() + 3000;
    WB.applyTemplateFix(payload, { track: settings.track }).then(function () {
      toast('Diperbaiki');
      return runTemplate().then(function () { return runCheck({ force: true, silent: true }); });
    }).catch(function (err) { btn.disabled = false; setStatus(errMsg(err), 'err'); });
  }

  // Hasil Cek Template → "saran" untuk ReportCore (lokasi dipetakan ke paragraf Word).
  // Template mengikuti skema laporan: tidak sesuai = merah (perlu diperbaiki), perlu dicek = biru (saran).
  var TPL_COLOR = { bad: 'Red', warn: 'Turquoise' };
  function templateCommentSuggestions(includeOk, highlight) {
    var t = state.tpl; if (!t || !t.result || !state.paras) return [];
    return TC.reportComments(t.result, { includeOk: includeOk }).filter(function (c) { return !isTplDismissed(c.id); }).map(function (c, i) {
      var wi = c.loc && c.loc.story === 'body' ? t.map[c.loc.index] : null;
      if (wi == null || !state.paras[wi]) return null;
      var text = state.paras[wi].text, lead = text.length - text.replace(/^\s+/, '').length;
      var off = c.loc.find ? text.indexOf(c.loc.find) : -1;
      var loc = off >= 0 ? { offset: off, length: c.loc.find.length } : { offset: lead, length: Math.max(1, text.trim().length) };
      var sev = c.status === 'bad' ? 'error' : c.status === 'warn' ? 'suggestion' : 'info';
      return { id: 'tpl' + i, key: 'tpl§' + c.id, kind: 'info', severity: sev, title: c.text, comment: c.text,
        color: highlight && TPL_COLOR[c.status] ? TPL_COLOR[c.status] : null, paraIndex: wi, offset: loc.offset, length: loc.length };
    }).filter(Boolean);
  }
  function tplReportPreview(rep, prefix) {
    return '<div class="list">' + rep.items.map(function (it) {
      var body = it.comment.replace(prefix || RC.TEMPLATE_PREFIX, '').trim();
      return '<div class="it rp-item"><span class="sw ' + (it.color ? SW[it.color] || 'yellow' : 'none') + '"></span><div class="rp-body"><div class="rp-anchor">“' + esc(it.text.length > 60 ? it.text.slice(0, 60) + '…' : it.text) + '”</div><div class="rp-text">' + esc(body) + '</div></div></div>';
    }).join('') + '</div>';
  }
  function templateReport() {
    var out = $('tplReportResult'), btn = $('btnTplReport');
    btn.disabled = true;
    setStatus('Menyiapkan komentar template…', 'busy');
    runTemplate().then(function () { return ensureFresh(); }).then(freshManaged).then(function () {
      if (!state.tpl || !state.tpl.result) throw new Error('Cek template belum berhasil dijalankan.');
      var sugg = templateCommentSuggestions($('tplRpOk').checked, $('tplRpHl').checked);
      var rep = RC.build(state.st, sugg, { includeYears: false, includeDoi: false, managed: state.managed, prefix: RC.TEMPLATE_PREFIX,
        rawTexts: state.paras.map(function (p) { return p.text; }) });
      if (!rep.items.length) { out.innerHTML = '<div class="empty">Tidak ada hasil untuk dijadikan komentar.</div>'; setStatus('Tidak ada komentar template.'); return; }
      return deliverComments(rep, { out: out, replace: 'template', hl: true, preview: tplReportPreview, what: 'komentar template' });
    }).catch(function (e) {
      setStatus(errMsg(e), 'err');
      out.insertAdjacentHTML('afterbegin', '<div class="blocked">' + esc(errMsg(e)) + '</div>');
    }).then(function () { btn.disabled = false; });
  }
  function templateReportRemove() {
    setStatus('Menghapus komentar template…', 'busy');
    state.suppressUntil = Date.now() + 4000;
    WB.removeReport('template').then(function (n) {
      setStatus(n ? n + ' komentar template dihapus.' : 'Tidak ada komentar template di dokumen ini.');
      $('tplReportResult').innerHTML = '';
    }).catch(function (e) { setStatus(errMsg(e), 'err'); });
  }


  // ================= KONSISTENSI ISTILAH =================
  // Memakai model OOXML yang sama dengan Cek Template (dibaca sekali), lalu TermCore.analyze.
  // Temuan yang diabaikan diingat per naskah dan tidak ikut laporan komentar.
  var TERM_DISMISS_KEY = 'cekSitasi.termDismissed.v1';
  var termDismissed = new Set();
  try { (JSON.parse(localStorage.getItem(TERM_DISMISS_KEY) || '[]')).forEach(function (k) { termDismissed.add(k); }); } catch (e) { /* abaikan */ }
  function saveTermDismissed() { try { localStorage.setItem(TERM_DISMISS_KEY, JSON.stringify(Array.from(termDismissed).slice(-800))); } catch (e) { /* abaikan */ } }
  function termKey(id) { return tplDocKey() + '§' + id; }
  function isTermDismissed(id) { return termDismissed.has(termKey(id)); }
  var TERM_GROUPS = [
    ['term', 'Nama variabel & istilah'], ['typo', 'Salah ketik dalam istilah'], ['acronym', 'Singkatan'], ['synonym', 'Kemungkinan sinonim'],
    ['spelling', 'Ejaan UK / US'], ['compound', 'Tanda hubung & kata gabungan'], ['keyword', 'Kata kunci']
  ];

  function runTerms(opts) {
    var o = opts && opts.type === undefined ? opts : {};
    if (state.termBusy || !TM) return Promise.resolve();
    state.termBusy = true;
    $('btnTermRun').disabled = true;
    return runTemplate({ silent: o.silent }).then(function () {
      if (!state.tpl || !state.tpl.result) throw new Error('Dokumen tidak bisa dibaca.');
      if (!o.silent) setStatus('Memeriksa konsistensi istilah…', 'busy');
      return new Promise(function (res) { setTimeout(res, 0); });
    }).then(function () {
      state.term = { result: TM.analyze(state.tpl.model, { template: state.tpl.result }), at: new Date(), cursor: {}, hash: state.tpl.hash };
      renderTerms();
      if (!o.silent) setStatus('Cek istilah selesai.');
    }).catch(function (e) {
      setStatus('Cek istilah gagal: ' + errMsg(e), 'err');
      $('termResult').innerHTML = '<div class="blocked">' + esc(errMsg(e)) + '</div>';
    }).then(function () { state.termBusy = false; $('btnTermRun').disabled = false; });
  }

  function renderTerms() {
    var t = state.term, r = t && t.result;
    if (!r) return;
    var live = r.findings.filter(function (f) { return !isTermDismissed(f.id); });
    var nBad = live.filter(function (f) { return f.status === 'bad'; }).length, nWarn = live.filter(function (f) { return f.status === 'warn'; }).length;
    $('termSummary').hidden = false;
    $('termReportBox').hidden = false;
    $('termBad').textContent = nBad; $('termWarn').textContent = nWarn;
    $('termAcr').textContent = r.acronyms.filter(function (a, i, all) { return all.findIndex(function (b) { return b.abbr === a.abbr; }) === i; }).length;
    $('termTerms').textContent = r.stats.terms;
    $('termWhen').textContent = 'Diperiksa ' + t.at.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }) + (r.lang === 'id' ? ' · Bahasa Indonesia' : ' · English');
    $('termCount').textContent = nBad + nWarn ? nBad + nWarn : '';
    $('termCount').classList.toggle('soft', !nBad);
    var nDis = r.findings.length - live.length;
    var h = nDis ? '<div class="dismiss-bar">' + nDis + ' temuan diabaikan — tidak ikut laporan komentar. <button class="ghost-link" data-xrestore="all" type="button">Tampilkan semua lagi</button></div>' : '';
    if (!live.filter(function (f) { return f.status !== 'info'; }).length) h += '<div class="verified">Tidak ditemukan istilah yang ditulis tidak konsisten.</div>';
    TERM_GROUPS.forEach(function (g) {
      var items = live.filter(function (f) { return f.group === g[0] && f.status !== 'info'; });
      if (!items.length) return;
      h += '<section class="tgroup"><div class="group-h">' + esc(g[1]) + '<span class="gcount ' + (items.some(function (f) { return f.status === 'bad'; }) ? 'bad' : 'warn') + '">' + items.length + '</span></div>' +
        '<div class="cards">' + items.map(termCard).join('') + '</div></section>';
    });
    var info = live.filter(function (f) { return f.status === 'info'; });
    if (info.length) h += '<details class="fold inner"><summary>Catatan lain (' + info.length + ')</summary><div class="fold-body"><div class="cards">' + info.map(termCard).join('') + '</div></div></details>';
    var dis = r.findings.filter(function (f) { return isTermDismissed(f.id); });
    if (dis.length) h += '<div class="ok-list">' + dis.map(function (f) {
      return '<div class="ok-row dismissed" data-xid="' + esc(f.id) + '">' + stIcon(f.status === 'bad' ? 'bad' : f.status) + '<span class="ok-t">' + esc(f.title) + ' <em>(diabaikan)</em></span>' +
        '<button class="text-btn" data-xrestore="' + esc(f.id) + '" type="button">Tampilkan</button></div>';
    }).join('') + '</div>';
    $('termResult').innerHTML = h;
  }
  function termCard(f) {
    var st = f.status === 'bad' ? 'bad' : f.status;
    var h = '<article class="card term-card sev-' + (st === 'bad' ? 'error' : st) + '" data-xid="' + esc(f.id) + '">';
    h += '<div class="card-head">' + stIcon(st) + '<span class="card-title">' + esc(f.title) + '</span>' +
      '<button class="xbtn card-x" data-xdismiss="' + esc(f.id) + '" type="button" title="Abaikan — tidak ikut laporan komentar" aria-label="Abaikan temuan ini">×</button></div>';
    if (f.forms && f.forms.length) {
      h += '<ul class="forms">' + f.forms.map(function (fm, i) {
        return '<li class="' + (fm.dominant ? 'dom' : '') + '"><span class="fm-label">' + esc(fm.label) + '</span><span class="fm-n">' + fm.count + '×</span>' +
          (fm.dominant ? '<span class="fm-tag">' + (f.group === 'acronym' && !/^acr:(multi|samefull|twonames)/.test(f.id) ? 'acuan' : 'saran') + '</span>' : '') +
          (fm.note ? '<span class="fm-note">' + esc(fm.note) + '</span>' : '') +
          (fm.occ && fm.occ.length ? '<button class="text-btn fm-go" data-xform="' + i + '" type="button" title="Tampilkan kemunculan berikutnya di dokumen">Lihat' + (fm.occ.length > 1 ? ' <span class="fm-pos" data-pos="' + i + '"></span>' : '') + '</button>' : '') + '</li>';
      }).join('') + '</ul>';
    }
    if (f.detail) h += '<p class="desc">' + esc(f.detail) + '</p>';
    if (f.fix && f.fix.items.length) {
      h += '<div class="actions"><button class="accept" data-xact="fix" type="button">' + esc(f.fix.label) + '</button>' +
        '<span class="fine">' + f.fix.items.length + ' tempat' + (settings.track ? ' · sebagai Track Changes' : '') + '</span></div>';
    }
    return h + '</article>';
  }
  function termOccurrence(o) {
    var m = state.tpl.model.body[o.index];
    var wi = state.tpl.map[o.index];
    if (wi == null || !m) return null;
    var occ = AC.occurrenceIndex(m.text, o.text, o.offset, false);
    return { paraIndex: wi, text: o.text, offset: o.offset, occurrence: Math.max(0, occ) };
  }
  function onTermClick(e) {
    var dz = e.target.closest('[data-xdismiss],[data-xrestore]');
    if (dz && state.term) {
      if (dz.dataset.xdismiss) { termDismissed.add(termKey(dz.dataset.xdismiss)); toast('Diabaikan — tidak ikut laporan'); }
      else if (dz.dataset.xrestore === 'all') { var pre = tplDocKey() + '§'; Array.from(termDismissed).forEach(function (k) { if (k.indexOf(pre) === 0) termDismissed.delete(k); }); }
      else termDismissed.delete(termKey(dz.dataset.xrestore));
      saveTermDismissed(); renderTerms(); renderReportCounts();
      return;
    }
    var card = e.target.closest('[data-xid]'); if (!card || !state.term) return;
    var f = state.term.result.findings.find(function (x) { return x.id === card.dataset.xid; }); if (!f) return;
    var go = e.target.closest('[data-xform]');
    if (go) {
      var fi = +go.dataset.xform, fm = f.forms[fi], key = f.id + '#' + fi;
      var n = state.term.cursor[key] == null ? 0 : (state.term.cursor[key] + 1) % fm.occ.length;
      state.term.cursor[key] = n;
      var pos = go.querySelector('.fm-pos'); if (pos) pos.textContent = (n + 1) + '/' + fm.occ.length;
      var loc = termOccurrence(fm.occ[n]);
      if (!loc) { setStatus('Lokasinya tidak ditemukan lagi — klik "Periksa istilah".', 'err'); return; }
      WB.select({ kind: 'replace', paraIndex: loc.paraIndex, original: loc.text, occurrence: loc.occurrence }).catch(function (err) { setStatus(errMsg(err), 'err'); });
      return;
    }
    var btn = e.target.closest('[data-xact=fix]');
    if (!btn || !f.fix) return;
    var skipped = 0;
    var items = f.fix.items.map(function (it) {
      var l = termOccurrence(it); if (!l) { skipped++; return null; }
      if (CM && state.managed && CM.managedAt(state.managed, l.paraIndex, l.offset, l.offset + it.length)) { skipped++; return null; }
      return { paraIndex: l.paraIndex, text: it.text, next: it.next, occurrence: l.occurrence };
    }).filter(Boolean);
    if (!items.length) { setStatus('Tidak ada yang bisa diganti otomatis — klik "Periksa istilah" lalu ulangi.', 'err'); return; }
    btn.disabled = true;
    state.suppressUntil = Date.now() + 4000;
    WB.applyTemplateFix({ kind: 'many', items: items, stale: 'Teks sudah berubah sejak diperiksa. Klik "Periksa istilah" lalu ulangi.' }, { track: settings.track }).then(function () {
      toast(items.length + ' tempat diseragamkan' + (skipped ? ' (' + skipped + ' dilewati)' : ''));
      return runTerms().then(function () { return runCheck({ force: true, silent: true }); });
    }).catch(function (err) { btn.disabled = false; setStatus(errMsg(err), 'err'); });
  }

  // Temuan istilah → "saran" ReportCore. Perlu diperbaiki = merah, perlu dicek = biru, catatan = tanpa sorot.
  function termCommentSuggestions(includeInfo, highlight) {
    var t = state.term; if (!t || !t.result || !state.paras || !state.tpl) return [];
    return TM.reportComments(t.result, { includeInfo: includeInfo, skip: function (f) { return isTermDismissed(f.id); } }).map(function (c, i) {
      var l = termOccurrence({ index: c.loc.index, offset: c.loc.offset, text: c.loc.find });
      if (!l || !state.paras[l.paraIndex]) return null;
      var text = state.paras[l.paraIndex].text, off = -1, k = -1;
      for (var n = 0; n <= l.occurrence; n++) { k = text.indexOf(c.loc.find, k + 1); if (k < 0) break; off = k; }
      if (off < 0) off = text.indexOf(c.loc.find);
      var loc = off >= 0 ? { offset: off, length: c.loc.find.length } : { offset: 0, length: Math.max(1, text.length) };
      var sev = c.status === 'bad' ? 'error' : c.status === 'warn' ? 'suggestion' : 'info';
      return { id: 'term' + i, key: 'term§' + c.id + '§' + i, kind: 'info', severity: sev, title: c.text, comment: c.text,
        color: highlight && TPL_COLOR[c.status] ? TPL_COLOR[c.status] : null, paraIndex: l.paraIndex, offset: loc.offset, length: loc.length };
    }).filter(Boolean);
  }
  function termReport() {
    var out = $('termReportResult'), btn = $('btnTermReport');
    btn.disabled = true;
    runTerms().then(function () { return ensureFresh(); }).then(freshManaged).then(function () {
      if (!state.term || !state.term.result) throw new Error('Cek istilah belum berhasil dijalankan.');
      setStatus('Menyiapkan komentar istilah…', 'busy');
      var sugg = termCommentSuggestions($('termRpInfo').checked, $('termRpHl').checked);
      var rep = RC.build(state.st, sugg, { includeYears: false, includeDoi: false, managed: state.managed, prefix: RC.TERM_PREFIX,
        rawTexts: state.paras.map(function (p) { return p.text; }) });
      if (!rep.items.length) { out.innerHTML = '<div class="empty">Tidak ada temuan untuk dijadikan komentar.</div>'; setStatus('Tidak ada komentar istilah.'); return; }
      return deliverComments(rep, { out: out, replace: 'term', hl: true, preview: function (x) { return tplReportPreview(x, RC.TERM_PREFIX); }, what: 'komentar istilah' });
    }).catch(function (e) {
      setStatus(errMsg(e), 'err');
      out.insertAdjacentHTML('afterbegin', '<div class="blocked">' + esc(errMsg(e)) + '</div>');
    }).then(function () { btn.disabled = false; });
  }
  function termReportRemove() {
    setStatus('Menghapus komentar istilah…', 'busy');
    state.suppressUntil = Date.now() + 4000;
    WB.removeReport('term').then(function (n) {
      setStatus(n ? n + ' komentar istilah dihapus.' : 'Tidak ada komentar istilah di dokumen ini.');
      $('termReportResult').innerHTML = '';
    }).catch(function (e) { setStatus(errMsg(e), 'err'); });
  }

  // ================= LAPORAN KOMENTAR =================
  function reportMode() { var r = document.querySelector('input[name=rpMode]:checked'); return r ? r.value : 'inplace'; }
  function reportSuggestions() { return state.suggestions.filter(function (s) { return !dismissed.has(s.key) && !s.quiet; }); }
  // Laporan keseluruhan: Validator + Metadata (DOI, tanpa DOI, tahun, Scopus) + Template + ringkasan,
  // dibangun SEKALI sehingga komentar di lokasi yang sama digabung dan hasilnya satu dokumen.
  function reportTemplateSuggestions() {
    if (!$('rpTpl').checked || !state.tpl || !state.tpl.result) return [];
    return templateCommentSuggestions($('rpTplOk').checked, true).map(function (x) {
      return Object.assign({}, x, { id: 'rp-' + x.id, countAs: 'template', comment: 'Template — ' + x.comment });
    });
  }
  function reportTermSuggestions() {
    if (!$('rpTerm').checked || !state.term || !state.term.result) return [];
    return termCommentSuggestions(false, true).map(function (x) { return Object.assign({}, x, { id: 'rp-' + x.id, countAs: 'term' }); });
  }
  function buildReport() {
    if (!state.st || !RC) return null;
    var tpl = reportTemplateSuggestions(), term = reportTermSuggestions();
    var rep = RC.build(state.st, reportSuggestions().concat(tpl, term), {
      includeErrors: $('rpErr').checked, includeSuggestions: $('rpSug').checked, includeInfo: true,
      includeYears: $('rpYear').checked, includeDoi: $('rpDoi').checked, includeNoDoi: $('rpNoDoi').checked,
      includeScopus: $('rpScopus').checked, scopus: state.scopus,
      summary: $('rpSummaryChk').checked ? summaryData({ validator: $('rpErr').checked || $('rpSug').checked, meta: $('rpDoi').checked || $('rpNoDoi').checked || $('rpYear').checked || $('rpScopus').checked, template: $('rpTpl').checked, term: $('rpTerm').checked }) : null,
      years: settings.years, references: state.result ? state.result.references : [], online: settings.online ? state.online : null,
      styleId: state.styleId, managed: state.managed, rawTexts: state.paras ? state.paras.map(function (p) { return p.text; }) : null
    });
    rep.templateCount = tpl.length; rep.termCount = term.length;
    return rep;
  }
  function renderReportCounts() {
    var rep = buildReport();
    var c = rep ? rep.counts : null;
    $('rpErrN').textContent = c ? c.error : '–'; $('rpSugN').textContent = c ? c.suggestion : '–';
    var pendingDoi = settings.online && state.onlineTotal && state.onlineDone < state.onlineTotal;
    $('rpMetaN').textContent = c ? (c.year + c.doi + c.nodoi + c.scopus) + (pendingDoi ? '…' : '') : '–';
    $('rpTplN').textContent = !$('rpTpl').checked ? '–' : state.tpl && state.tpl.result && c ? c.template : 'Belum';
    $('rpTermN').textContent = !$('rpTerm').checked ? '–' : state.term && state.term.result && c ? c.term : 'Belum';
    return rep;
  }
  var SW = { Red: 'red', Yellow: 'yellow', Turquoise: 'cyan' };
  function reportPreviewHtml(rep, prefix, noDoiWait) {
    var h = '<div class="stat-row"><span class="stat"><b>' + rep.items.length + '</b> komentar</span>' +
      (rep.total !== rep.items.length ? '<span class="stat"><b>' + rep.total + '</b> temuan (lokasi sama digabung)</span>' : '') +
      (rep.managed ? '<span class="stat"><b>' + rep.managed + '</b> di luar field ' + esc(CM.nameOf(state.managed.primary)) + '</span>' : '') + '</div>';
    if (!noDoiWait && settings.online && state.onlineTotal && state.onlineDone < state.onlineTotal && $('rpDoi').checked) h += '<div class="blocked info">Cek DOI masih berjalan (' + state.onlineDone + '/' + state.onlineTotal + '). DOI yang belum selesai dicek tidak ikut di laporan ini.</div>';
    if (rep.unanchored) h += '<div class="blocked">' + rep.unanchored + ' temuan tidak bisa ditempel tanpa menyentuh field pengelola sitasi, jadi tidak dimasukkan.</div>';
    if (!rep.items.length) return h + '<div class="empty">Tidak ada temuan untuk kategori yang dicentang.</div>';
    h += '<div class="list">' + rep.items.slice(0, 80).map(function (it, i) {
      var body = it.comment.replace(prefix || RC.PREFIX, '').trim();
      return '<div class="it rp-item"><span class="sw ' + (it.color ? SW[it.color] || 'yellow' : 'none') + '" title="' + (it.color ? 'Disorot' : 'Tidak disorot') + '"></span>' +
        '<div class="rp-body"><div class="rp-anchor">“' + esc(it.text.length > 70 ? it.text.slice(0, 70) + '…' : it.text) + '”</div><div class="rp-text">' + esc(body.length > 320 ? body.slice(0, 320) + '…' : body) + '</div></div>' +
        (prefix ? '' : '<button class="ghost small" data-rp="' + i + '" type="button">Lihat</button>') + '</div>';
    }).join('') + (rep.items.length > 80 ? '<div class="it ctx">… dan ' + (rep.items.length - 80) + ' komentar lainnya</div>' : '') + '</div>';
    return h;
  }
  function reportPreview() {
    return ensureFresh().then(function () {
      if ($('rpTpl').checked && (!(state.tpl && state.tpl.result) || isStale(state.tpl))) return runTemplate({ silent: true }).then(ensureFresh);
    }).then(function () {
      if ($('rpTerm').checked && (!(state.term && state.term.result) || isStale(state.term))) return runTerms({ silent: true }).then(ensureFresh);
    }).then(function () {
      if ($('rpScopus').checked && !state.scopus) return ensureScopus();
    }).then(function () {
      var rep = renderReportCounts();
      state.report = rep;
      $('reportResult').innerHTML = rep ? reportPreviewHtml(rep) : '';
      state.reportPreviewShown = true;
      return rep;
    });
  }
  // Siapkan semua sumber laporan keseluruhan: template dijalankan, Scopus dimuat, cek DOI ditunggu.
  function prepareFullReport() {
    return ensureFresh().then(freshManaged).then(function () {
      return $('rpTpl').checked ? runTemplate() : null;
    }).then(function () { return $('rpTerm').checked ? runTerms() : null; }).then(function () { return ensureFresh(); }).then(function () {
      return $('rpScopus').checked ? ensureScopus() : null;
    }).then(function () { return $('rpDoi').checked || $('rpNoDoi').checked ? waitOnline(true) : null; });
  }
  function reportApply() {
    var out = $('reportResult'), btn = $('btnReportApply');
    state.reportPreviewShown = false;
    btn.disabled = true;
    setStatus('Menyiapkan laporan keseluruhan…', 'busy');
    prepareFullReport().then(function () {
      var rep = renderReportCounts();
      state.report = rep;
      if (!rep || !rep.items.length) { out.innerHTML = rep ? reportPreviewHtml(rep) : ''; setStatus('Tidak ada temuan untuk dijadikan komentar.'); return; }
      var notes = [];
      if ($('rpScopus').checked && !state.scopus) notes.push('Data Scopus tidak dapat dimuat (periksa koneksi); status Scopus tidak ikut di laporan.');
      if ($('rpTpl').checked && !(state.tpl && state.tpl.result)) notes.push('Cek Template gagal dijalankan; hasil template tidak ikut di laporan.');
      if ($('rpTerm').checked && !(state.term && state.term.result)) notes.push('Cek istilah gagal dijalankan; hasil istilah tidak ikut di laporan.');
      return deliverComments(rep, { out: out, note: notes.join(' ') || null, replace: 'all', hl: $('rpHl').checked, preview: reportPreviewHtml, what: 'komentar laporan' });
    }).catch(function (e) {
      setStatus(errMsg(e), 'err');
      out.insertAdjacentHTML('afterbegin', '<div class="blocked">' + esc(errMsg(e)) + '</div>');
    }).then(function () { btn.disabled = false; });
  }
  // Komentar ditulis ke dokumen ini (WordApi 1.4) atau ke salinan berkomentar (Word lama /
  // pilihan "Salinan berkomentar" di tab Laporan). o: { out, replace, hl, preview, what }
  function deliverComments(rep, o) {
    var out = o.out, mode = reportMode();
    if (mode === 'copy') return commentCopy(rep, o);
    setStatus('Menambahkan ' + rep.items.length + ' ' + o.what + '…', 'busy');
    state.suppressUntil = Date.now() + 6000;
    return WB.insertReport(rep.items, { highlight: o.hl, replace: o.replace }).then(function (r) {
      setStatus(r.added + ' ' + o.what + ' ditambahkan' + (r.wantHighlight ? ', ' + (r.highlighted || 0) + ' disorot' : '') + '.');
      out.innerHTML = (o.note ? '<div class="blocked info">' + esc(o.note) + '</div>' : '') + '<div class="verified">' + r.added + ' ' + o.what + ' ditambahkan ke dokumen ini' + (r.removed ? ' (menggantikan ' + r.removed + ' ' + o.what + ' sebelumnya)' : '') +
        '. Buka <b>Tinjau › Tampilkan Komentar</b> untuk membacanya.</div>' +
        (r.wantHighlight ? (r.highlighted >= r.wantHighlight ? '<div class="fine">Sorotan warna terpasang pada ' + r.highlighted + ' komentar.</div>'
          : '<div class="blocked">Word hanya memasang sorotan pada ' + (r.highlighted || 0) + ' dari ' + r.wantHighlight + ' komentar. Pilih <b>Salinan berkomentar</b> di bawah "Ditulis ke" — di salinan, sorotan ditulis langsung ke file sehingga selalu tampil.</div>') : '') +
        (r.approximate ? '<div class="blocked">' + r.approximate + ' komentar ditempel di seluruh paragraf karena teks persisnya tidak ditemukan.</div>' : '') +
        (r.failed ? '<div class="blocked">' + r.failed + ' komentar gagal ditambahkan.</div>' : '') + o.preview(rep);
      toast('Komentar dibuat');
    }, function (e) {
      if (e && e.code === 'CommentsUnsupported') {
        var r = document.querySelector('input[name=rpMode][value=copy]');
        if (r && !r.disabled) { r.checked = true; settings.reportMode = 'copy'; saveSettings(); syncReportMode(); return commentCopy(rep, o); }
      }
      throw e;
    });
  }
  function commentCopy(rep, o) {
    var out = o.out;
    if (!WB.canReadFile || !WB.canReadFile()) throw new Error('Word versi ini tidak mengizinkan add-in membaca file dokumen. Pilih "Dokumen ini" di tab Laporan.');
    setStatus('Membaca dokumen…', 'busy');
    var items = o.hl ? rep.items : rep.items.map(function (it) { return Object.assign({}, it, { color: null }); });
    return WB.readDocxFile().then(function (bytes) {
      setStatus('Menulis komentar ke salinan…', 'busy');
      return window.DocxCommenter.commentDocx(bytes, items, state.paras);
    }).then(function (res) {
      state.lastReportBase64 = res.base64;
      var info = (o.note ? '<div class="blocked info">' + esc(o.note) + '</div>' : '') + '<div class="verified">' + res.added + ' ' + o.what + ' ditulis ke salinan' + (res.failed ? ' (' + res.failed + ' lokasi tidak ditemukan)' : '') + '. Naskah ini tidak diubah.</div>';
      setStatus('Membuka salinan berkomentar…', 'busy');
      return WB.openNewDocument(res.base64).then(function () {
        setStatus('Salinan berkomentar dibuka di jendela baru — simpan dengan nama baru.');
        out.innerHTML = info + '<p class="fine">Salinan dibuka di jendela Word baru. Simpan dengan nama baru (mis. <i>naskah-berkomentar.docx</i>).</p>' + o.preview(rep);
        toast('Salinan berkomentar dibuka');
      }, function (err) {
        setStatus('Word tidak bisa membuka dokumen baru otomatis.', 'err');
        out.innerHTML = info + '<div class="blocked">Word menolak membuka dokumen baru (' + esc(errMsg(err)) + '). <button class="ghost small" data-dl="report" type="button">Unduh .docx berkomentar</button></div>' + o.preview(rep);
      });
    });
  }
  function reportRemove() {
    setStatus('Menghapus komentar…', 'busy');
    state.suppressUntil = Date.now() + 4000;
    WB.removeReport('all').then(function (n) {
      setStatus(n ? n + ' komentar Cek Sitasi dihapus.' : 'Tidak ada komentar Cek Sitasi di dokumen ini.');
      $('reportResult').innerHTML = ''; state.reportPreviewShown = false;
    }).catch(function (e) { setStatus(errMsg(e), 'err'); });
  }
  function downloadBase64(b64, name) {
    if (!b64) return;
    var bin = atob(b64), arr = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    var url = URL.createObjectURL(new Blob([arr], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
    var a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 3000);
  }
  function onReportClick(e) {
    if (e.target && e.target.dataset && e.target.dataset.dl === 'report') { downloadBase64(state.lastReportBase64, 'naskah-berkomentar.docx'); return; }
    var b = e.target.closest('[data-rp]'); if (!b || !state.report) return;
    var it = state.report.items[+b.dataset.rp]; if (!it) return;
    var sel = it.whole || !it.text ? { kind: 'paragraph', paraIndex: it.paraIndex } : { kind: 'replace', paraIndex: it.paraIndex, original: it.head || it.text, occurrence: it.head ? it.headOccurrence : it.occurrence };
    WB.select(sel).catch(function (err) { setStatus(errMsg(err), 'err'); });
  }
  function syncReportMode() {
    $('btnReportApply').textContent = reportMode() === 'copy' ? 'Buat salinan berkomentar (semua fitur)' : 'Buat laporan keseluruhan';
  }

  // ================= INISIALISASI =================
  var debounceTimer;
  function onDocChanged(info) {
    if (!settings.auto || Date.now() < state.suppressUntil) return;
    clearTimeout(debounceTimer);
    debounceTimer = setTimeout(function () { runCheck({ silent: true }); }, info && info.selectionOnly ? 2500 : 1500);
  }

  function bind() {
    // Ikon "Periksa ulang" di kepala panel: periksa ulang dokumen, lalu tab Template/Istilah bila sedang terbuka.
    $('btnCheck').addEventListener('click', function () {
      runCheck({ force: true }).then(function () {
        if (visible('tpl')) return runTemplate();
        if (visible('term')) return runTerms();
      });
    });
    $('styleSel').addEventListener('change', function () { state.online = {}; runCheck({ force: true }); });
    document.querySelectorAll('.tab').forEach(function (b) { b.addEventListener('click', function () { showTab(b.dataset.tab); }); });
    document.querySelector('.tabs').addEventListener('keydown', function (e) {
      var next = e.key === 'ArrowDown' || e.key === 'ArrowRight', prev = e.key === 'ArrowUp' || e.key === 'ArrowLeft';
      if (!next && !prev) return;
      var tabs = Array.from(document.querySelectorAll('.tab')); var i = tabs.indexOf(document.activeElement); if (i < 0) return;
      e.preventDefault();
      var n = tabs[(i + (next ? 1 : tabs.length - 1)) % tabs.length]; n.focus(); showTab(n.dataset.tab);
    });
    $('btnTplRulesOpen').addEventListener('click', function () { showTab('settings'); var b = $('tplRulesBox'); if (b) b.scrollIntoView({ block: 'start' }); });
    $('filters').addEventListener('click', function (e) { var c = e.target.closest('.chip'); if (!c) return; state.filter = c.dataset.filter; renderAll(); });
    $('cards').addEventListener('click', onCardClick);
    $('btnAcceptAll').addEventListener('click', acceptAll);
    $('btnLinkPreview').addEventListener('click', function () { linkPreview().catch(function (e) { setStatus(errMsg(e), 'err'); }); });
    $('btnLinkApply').addEventListener('click', linkApply);
    bindColorControls();
    document.querySelectorAll('input[name=lkMode]').forEach(function (r) { r.addEventListener('change', function () { settings.linkMode = linkMode(); saveSettings(); syncLinkMode(); }); });
    $('linkResult').addEventListener('click', function (e) { if (e.target && e.target.id === 'btnDlLinked') downloadLinked(); });
    $('metaList').addEventListener('click', onMetaClick);
    $('mFilters').addEventListener('click', function (e) { var c = e.target.closest('.chip'); if (!c) return; state.metaFilter = c.dataset.mf; renderMeta(); });
    $('mYears').value = String(settings.years);
    $('mYears').addEventListener('change', function () { settings.years = +$('mYears').value; $('rpYears').value = String(settings.years); saveSettings(); renderMeta(); });
    $('btnScopus').addEventListener('click', function () { settings.scopus = true; saveSettings(); loadScopus(); });
    $('sumOnlBtn').addEventListener('click', function () { showTab('meta'); });
    $('btnUnlink').addEventListener('click', unlink);
    $('btnConvPreview').addEventListener('click', convPreview);
    $('btnConvApply').addEventListener('click', convApply);
    $('convResult').addEventListener('click', function (e) {
      var b = e.target.closest('[data-act=goto]'); if (!b) return;
      var item = b.dataset.orig ? { kind: 'replace', paraIndex: +b.dataset.para, original: b.dataset.orig, occurrence: +b.dataset.occ } : { kind: 'paragraph', paraIndex: +b.dataset.para };
      WB.select(item).catch(function (err) { setStatus(errMsg(err), 'err'); });
    });
    $('cvTo').addEventListener('change', function () { state.convPlan = null; $('btnConvApply').disabled = true; });
    $('btnTplRun').addEventListener('click', runTemplate);
    $('btnTplReport').addEventListener('click', templateReport);
    $('btnTplReportRemove').addEventListener('click', templateReportRemove);
    $('tplReportBox').addEventListener('click', function (e) { if (e.target.dataset && e.target.dataset.dl === 'report') downloadBase64(state.lastReportBase64, 'naskah-berkomentar.docx'); });
    $('tplResult').addEventListener('click', onTplClick);
    $('btnTermRun').addEventListener('click', runTerms);
    $('termResult').addEventListener('click', onTermClick);
    $('btnTermReport').addEventListener('click', termReport);
    $('btnTermReportRemove').addEventListener('click', termReportRemove);
    $('termReportBox').addEventListener('click', function (e) { if (e.target.dataset && e.target.dataset.dl === 'report') downloadBase64(state.lastReportBase64, 'naskah-berkomentar.docx'); });
    if (TC) bindTplRules();
    $('btnReportShortcut').addEventListener('click', function () { showTab('report'); reportPreview().catch(function (e) { setStatus(errMsg(e), 'err'); }); });
    $('btnReportPreview').addEventListener('click', function () { reportPreview().catch(function (e) { setStatus(errMsg(e), 'err'); }); });
    $('btnReportApply').addEventListener('click', reportApply);
    $('btnReportRemove').addEventListener('click', reportRemove);
    $('reportResult').addEventListener('click', onReportClick);
    $('btnMetaReport').addEventListener('click', metaReport);
    $('btnMetaReportRemove').addEventListener('click', metaReportRemove);
    $('metaReportBox').addEventListener('click', function (e) { if (e.target.dataset && e.target.dataset.dl === 'report') downloadBase64(state.lastReportBase64, 'naskah-berkomentar.docx'); });
    ['rpErr', 'rpSug', 'rpYear', 'rpDoi', 'rpNoDoi', 'rpScopus', 'rpTpl', 'rpTplOk', 'rpTerm', 'rpSummaryChk'].forEach(function (id) { $(id).addEventListener('change', function () { renderReportCounts(); if ($('reportResult').innerHTML) reportPreview(); }); });
    $('rpHl').checked = settings.reportHl !== false;
    $('rpHl').addEventListener('change', function () { settings.reportHl = $('rpHl').checked; saveSettings(); });
    $('rpYears').value = String(settings.years);
    $('rpYears').addEventListener('change', function () { settings.years = +$('rpYears').value; $('mYears').value = String(settings.years); saveSettings(); renderReportCounts(); renderMeta(); });
    document.querySelectorAll('input[name=rpMode]').forEach(function (r) { r.addEventListener('change', function () { settings.reportMode = reportMode(); saveSettings(); syncReportMode(); }); });
    [['setAuto', 'auto'], ['setUnderline', 'underline'], ['setOnline', 'online'], ['setTrack', 'track']].forEach(function (x) {
      var el = $(x[0]); el.checked = !!settings[x[1]];
      el.addEventListener('change', function () {
        settings[x[1]] = el.checked; saveSettings();
        if (x[1] === 'underline') refreshAnnotations();
        if (x[1] === 'online') { renderAll(); runOnline(); }
      });
    });
  }

  function start(hostOk) {
    bind();
    if (!hostOk) { setStatus('Buka panel ini dari Microsoft Word.', 'err'); return; }
    var caps = WB.caps();
    if (!caps.api14) {
      var tr = $('setTrack'); tr.checked = false; tr.disabled = true; settings.track = false;
      tr.parentNode.appendChild(document.createTextNode(' — butuh Word 2021 / Microsoft 365'));
      $('inplaceNote').textContent = 'Word versi ini belum punya bookmark API (WordApi 1.4); dicoba lewat mode kompatibilitas — bila gagal, otomatis beralih ke salinan tertaut.';
    }
    // Word di web tidak bisa membaca file .docx lewat add-in → pakai cara langsung.
    var canCopy = WB.canReadFile ? WB.canReadFile() : false;
    var mode = settings.linkMode || (caps.api14 && !canCopy ? 'inplace' : (caps.api14 ? 'inplace' : 'copy'));
    if (!canCopy) { mode = 'inplace'; document.querySelector('input[name=lkMode][value=copy]').disabled = true; }
    document.querySelector('input[name=lkMode][value=' + mode + ']').checked = true;
    syncLinkMode();
    // Laporan komentar: langsung di dokumen butuh API komentar (WordApi 1.4); kalau tidak, salinan.
    var rpMode = settings.reportMode || (caps.comments ? 'inplace' : 'copy');
    if (!caps.comments) {
      rpMode = 'copy';
      document.querySelector('input[name=rpMode][value=inplace]').disabled = true;
      $('rpInplaceNote').textContent = 'Butuh Word 2021 / Microsoft 365 / Word di web (API komentar). Di Word ini, pakai salinan berkomentar.';
      $('btnReportRemove').disabled = true;
    }
    if (!canCopy) {
      rpMode = caps.comments ? 'inplace' : rpMode;
      document.querySelector('input[name=rpMode][value=copy]').disabled = true;
      $('rpCopyNote').textContent = 'Word ini tidak mengizinkan add-in membaca file .docx (mis. Word di web) — pakai "Dokumen ini".';
    }
    if (!caps.comments && !canCopy) {
      // Kedua cara tidak tersedia: jangan biarkan tombol aktif lalu gagal saat diklik.
      $('btnReportApply').disabled = true;
      $('rpCopyNote').textContent = 'Word ini belum mendukung laporan komentar (butuh API komentar atau akses file .docx). Perbarui Word ke Microsoft 365 / Word 2021.';
    }
    document.querySelector('input[name=rpMode][value=' + rpMode + ']').checked = true;
    syncReportMode();
    WB.onAnnotationEvents({ clicked: onAnnotationClicked, popup: onAnnotationPopup });
    WB.onDocumentChanged(onDocChanged);
    runCheck({ force: true });
  }

  if (window.Office && Office.onReady && !window.CEK_SITASI_DEMO) {
    Office.onReady(function (info) {
      // Tema selalu terang, apa pun tema Office/sistem operasi.
      document.documentElement.dataset.theme = 'light';
      start(info.host === Office.HostType.Word);
    });
  } else if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', function () { start(true); });
  } else start(true);
})();
