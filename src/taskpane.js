/* UI task pane "Template Paste" */
(function () {
  "use strict";
  const E = window.TplEngine;
  const STORE = "tplpaste.v1";
  const $ = (s, el) => (el || document).querySelector(s);
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const fmtN = (n) => Number(n || 0).toLocaleString("id-ID");

  const state = {
    inWord: false,
    store: { active: null, profiles: {} },
    profile: null,
    mode: "section",
    pending: {}, // key -> {blocks:[], overrides:{}, items:[], images:0}
    backup: {},  // key -> OOXML isi yang dihapus (hanya selama panel terbuka)
    found: {},
    open: {},
  };

  /* ---------------- penyimpanan profil ---------------- */
  function loadStore() {
    try {
      const raw = localStorage.getItem(STORE);
      if (raw) state.store = JSON.parse(raw);
    } catch (e) { /* localStorage tidak tersedia */ }
    const st = state.store;
    if (!st.profiles) st.profiles = {};
    // migrasi: nama lama JEPSD -> JEPSI
    Object.keys(st.profiles).forEach((n) => {
      const p = st.profiles[n];
      if (p.base === "jepsd") p.base = "jepsi";
      if (n.startsWith("JEPSD")) {
        const nn = n.replace(/^JEPSD/, "JEPSI");
        p.name = nn; st.profiles[nn] = p; delete st.profiles[n];
        if (st.active === n) st.active = nn;
      }
    });
    if (st.presetsAdded) st.presetsAdded = st.presetsAdded.map((b) => (b === "jepsd" ? "jepsi" : b));
    // tandai profil lama yang berasal dari template bawaan
    Object.values(st.profiles).forEach((p) => { if (!p.base) { const pr = E.PRESETS.find((x) => x.name === p.name); p.base = pr ? pr.base : "aieds"; } });
    // tambahkan template bawaan yang belum pernah ditambahkan (yang sudah dihapus pengguna tidak dimunculkan lagi)
    st.presetsAdded = st.presetsAdded || Object.values(st.profiles).map((p) => p.base);
    E.PRESETS.forEach((pr) => {
      if (st.presetsAdded.includes(pr.base) && Object.keys(st.profiles).length) return;
      let n = pr.name, k = 2;
      while (st.profiles[n]) n = pr.name + " " + k++;
      st.profiles[n] = Object.assign(E.clone(pr), { name: n });
      if (!st.presetsAdded.includes(pr.base)) st.presetsAdded.push(pr.base);
    });
    // template bawaan yang nilai standarnya diperbarui (rev naik): salinan bawaan diganti versi baru;
    // batas kata, aturan cek, dan nama jurnal yang diatur pengguna tetap dipakai
    Object.keys(st.profiles).forEach((name) => {
      const p = st.profiles[name], pr = E.presetFor(p.base);
      if (!pr || !pr.rev || (p.rev || 0) >= pr.rev || pr.base !== p.base) return;
      if (name !== pr.name && p.name !== pr.name) return; // salinan buatan pengguna tidak disentuh
      const keep = { limits: p.limits, check: p.check, journal: p.journal };
      st.profiles[name] = Object.assign(E.clone(pr), { name: p.name || name }, ...Object.entries(keep).filter(([, v]) => v).map(([k, v]) => ({ [k]: v })));
      st.upgraded = (st.upgraded || []).concat(name);
    });
    // profil lama: aturan kutipan diganti ke APA 7 (versi lama: italic, tanpa penanganan atribusi)
    Object.values(st.profiles).forEach((p) => { if (p.quote && !p.quote.apa) delete p.quote; });
    // profil lama: tambahkan kartu ABSTRACT bila belum ada
    Object.values(st.profiles).forEach((p) => {
      if (Array.isArray(p.sections) && !p.sections.some((x) => x.kind === "abstract")) {
        p.sections.unshift(E.clone(E.presetFor(p.base).sections.find((x) => x.kind === "abstract")));
      }
    });
    if (!st.active || !st.profiles[st.active]) st.active = Object.keys(st.profiles)[0];
    state.profile = E.mergeProfile(st.profiles[st.active]);
    state.mode = state.profile.layout.insertMode || "section";
  }
  let saveTimer = null;
  function saveStore() {
    state.store.profiles[state.store.active] = state.profile;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => { try { localStorage.setItem(STORE, JSON.stringify(state.store)); } catch (e) { /* abaikan */ } }, 250);
    $("#profileLabel").textContent = state.store.active;
  }

  /* ---------------- toast ---------------- */
  let toastTimer;
  function toast(msg, kind, ms) {
    const t = $("#toast");
    t.textContent = msg;
    t.className = "toast show " + (kind || "");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (t.className = "toast"), ms || (kind === "err" ? 7000 : 3500));
  }
  function errMsg(e) {
    let m = (e && e.message) || String(e);
    if (e && e.debugInfo && e.debugInfo.errorLocation) m += " (" + e.debugInfo.errorLocation + ")";
    return m;
  }
  function needWord() {
    if (!state.inWord) { toast("Buka add-in ini dari Microsoft Word untuk menyisipkan ke dokumen.", "err"); return false; }
    return true;
  }

  /* ---------------- tab ---------------- */
  function initTabs() {
    document.querySelectorAll(".tab").forEach((b) => b.addEventListener("click", () => {
      document.querySelectorAll(".tab").forEach((x) => { x.classList.toggle("active", x === b); x.setAttribute("aria-selected", x === b ? "true" : "false"); });
      $("#content").scrollTop = 0;
      ["gen", "paste", "words", "check", "math", "template"].forEach((k) => $("#tab-" + k).classList.toggle("hidden", k !== b.dataset.tab));
      if (b.dataset.tab === "words") recount();
      if (b.dataset.tab === "check") renderCheckSettings();
    }));
  }

  /* ---------------- mode sisip ---------------- */
  function initMode() {
    const hints = {
      section: "Isi ditambahkan di bawah konten yang sudah ada pada bagian tersebut. Judul bagian dibuat otomatis bila belum ada.",
      cursor: "Isi disisipkan di posisi kursor. Bila kursor di baris kosong, isi masuk tepat di baris itu.",
    };
    const sync = () => {
      document.querySelectorAll("#modeSeg button").forEach((b) => b.classList.toggle("on", b.dataset.mode === state.mode));
      $("#modeHint").textContent = hints[state.mode];
    };
    document.querySelectorAll("#modeSeg button").forEach((b) => b.addEventListener("click", () => {
      state.mode = b.dataset.mode; state.profile.layout.insertMode = state.mode; saveStore(); sync();
    }));
    sync();
  }

  /* ---------------- kartu bagian ---------------- */
  const TYPE_OPTS = [
    ["body", "Isi"], ["heading2", "Heading 2"], ["heading3", "Heading 3"],
    ["quote", "Kutipan"], ["quoteAttr", "Atribusi"], ["equation", "Persamaan"], ["caption", "Caption"], ["note", "Catatan"], ["ref", "Referensi"], ["table", "Tabel"], ["skip", "Lewati"],
  ];
  const typeKey = (it) => (it.type === "heading" ? "heading" + (it.level || 2) : it.type);

  function pend(key) {
    return state.pending[key] || (state.pending[key] = { blocks: [], overrides: {}, items: [], images: 0 });
  }
  function sec(key) { return state.profile.sections.find((s) => s.key === key); }

const isAbs = (key) => { const x = sec(key); return !!x && x.kind === "abstract"; };
  function reclassify(key) {
    const p = pend(key);
    p.items = isAbs(key) ? E.classifyAbstract(p.blocks, sec(key), state.profile) : E.classify(p.blocks, sec(key), state.profile);
    Object.entries(p.overrides).forEach(([i, v]) => {
      const it = p.items[i];
      if (!it) return;
      if (v.startsWith("heading")) { it.type = "heading"; it.level = +v.slice(7); }
      else it.type = v;
    });
  }

  function runsHtml(runs, max) {
    let out = "", n = 0;
    for (const r of runs || []) {
      if (n >= max) break;
      let t = r.text.slice(0, max - n); n += t.length;
      t = esc(t);
      if (r.sub) t = "<sub>" + t + "</sub>";
      if (r.sup) t = "<sup>" + t + "</sup>";
      if (r.i) t = "<i>" + t + "</i>";
      if (r.b) t = "<b>" + t + "</b>";
      out += t;
    }
    return out + (n >= max ? "…" : "");
  }

  function itemWords(items) {
    return items.filter((i) => i.type !== "skip").reduce((a, i) => a + (i.type === "table" ? 0 : E.countWords((i.label ? i.label + " " : "") + E.plain(i.runs))), 0);
  }

  function renderSections() {
    const host = $("#sections");
    host.innerHTML = "";
    for (const s of state.profile.sections) {
      const p = pend(s.key);
      const live = p.items.filter((i) => i.type !== "skip");
      const card = document.createElement("section");
      card.className = "sec" + (state.open[s.key] ? " open" : "");
      card.dataset.key = s.key;
      const abs = s.kind === "abstract";
      const docPill = state.inWord ? (state.found[s.key] ? '<span class="pill indoc" title="Judul bagian ditemukan di dokumen">ada</span>'
        : abs ? '<span class="pill new" title="Judul ABSTRACT tidak ditemukan; gunakan mode Posisi kursor">tidak ada</span>' : '<span class="pill new" title="Judul bagian akan dibuat otomatis">baru</span>') : "";
      const words = itemWords(p.items), absLim = +state.profile.limits.abstractWords || 0;
      const readyPill = !live.length ? "" : abs
        ? `<span class="pill ready${absLim && words > absLim ? " over" : ""}">${fmtN(words)}${absLim ? " / " + fmtN(absLim) : ""} kata</span>`
        : `<span class="pill ready">${live.length} siap · ${fmtN(words)} kata</span>`;
      card.innerHTML = `
        <div class="sec-head">
          <svg class="chev" viewBox="0 0 16 16"><path d="M6 3l5 5-5 5" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>
          <div class="sec-title">${esc(s.title)}</div>
          ${readyPill}
          ${docPill}
        </div>
        <div class="sec-body">
          <div class="drop" contenteditable="true" spellcheck="false" data-key="${esc(s.key)}">Klik di sini lalu tekan Ctrl+V (⌘V) untuk menempel ${abs ? "abstrak (menggantikan abstrak yang ada di dokumen)" : "isi " + esc(titleCase(s.title))}</div>
          ${p.images ? `<p class="warnline">${p.images} gambar di tempelan diabaikan — sisipkan gambar langsung di Word.</p>` : ""}
          <div class="preview ${p.items.length ? "" : "hidden"}"></div>
          <div class="sec-meta ${p.items.length ? "" : "hidden"}">${summary(p.items)}</div>
          <div class="sec-actions">
            <button class="btn primary small act-insert" ${live.length ? "" : "disabled"}>${abs ? "Ganti abstrak di dokumen" : "Sisipkan ke dokumen"}</button>
            ${abs && !(state.profile.abstract && state.profile.abstract.tidy) ? "" : '<button class="btn small act-reformat" title="Terapkan format template ke isi yang sudah ada di bagian ini">Rapikan isi yang ada</button>'}
            <button class="btn small ghost act-clear" ${p.items.length ? "" : "disabled"} title="Kosongkan tempelan di panel ini (dokumen tidak berubah)">Kosongkan tempelan</button>
          </div>
          <div class="sec-actions danger-zone">
            <button class="btn small danger act-wipe" ${state.inWord && !state.found[s.key] ? "disabled" : ""} title="Hapus semua isi bagian ini di dokumen; judul bagian tetap ada">${abs ? "Kosongkan abstrak di dokumen" : "Hapus isi bagian ini di dokumen"}</button>
            ${state.backup[s.key] ? `<button class="btn small act-restore" title="Kembalikan isi yang terakhir dihapus">↶ Kembalikan isi yang dihapus</button>` : ""}
          </div>
        </div>`;
      host.appendChild(card);
      renderPreview(card, s.key);

      card.querySelector(".sec-head").addEventListener("click", () => { state.open[s.key] = !state.open[s.key]; card.classList.toggle("open"); });
      const drop = card.querySelector(".drop");
      drop.addEventListener("paste", (ev) => onPaste(ev, s.key, drop));
      drop.addEventListener("keydown", (ev) => { if (!(ev.ctrlKey || ev.metaKey) && ev.key.length === 1) ev.preventDefault(); });
      drop.addEventListener("drop", (ev) => ev.preventDefault());
      card.querySelector(".act-insert").addEventListener("click", () => doInsert([s.key]));
      const rf = card.querySelector(".act-reformat");
      if (rf) rf.addEventListener("click", () => doReformat(s.key));
      card.querySelector(".act-clear").addEventListener("click", () => { state.pending[s.key] = null; renderSections(); });
      card.querySelector(".act-wipe").addEventListener("click", () => doWipe([s.key]));
      const rb = card.querySelector(".act-restore");
      if (rb) rb.addEventListener("click", () => doRestore(s.key));
    }
  }

  function summary(items) {
    if (items.some((i) => i.type === "abstract")) {
      const lab = items.filter((i) => i.type === "abstract" && i.label).length;
      const sk = items.filter((i) => i.type === "skip" && i.why === "keywords").length;
      return (lab ? `Abstrak terstruktur: ${lab} label dibuat bold.` : "Abstrak satu bagian.") + (sk ? " Baris Keywords tidak dimasukkan." : "") + " Abstrak lama di dokumen akan diganti (bisa dikembalikan).";
    }
    const c = (t, l) => items.filter((i) => i.type === t && (l == null || i.level === l)).length;
    const parts = [];
    if (c("body")) parts.push(c("body") + " paragraf");
    if (c("heading")) parts.push(c("heading") + " sub-heading");
    if (c("ref")) parts.push(c("ref") + " referensi");
    if (c("caption")) parts.push(c("caption") + " caption");
    if (c("table")) parts.push(c("table") + " tabel");
    if (c("note")) parts.push(c("note") + " catatan");
    if (c("quote")) parts.push(c("quote") + " kutipan");
    if (c("quoteAttr")) parts.push(c("quoteAttr") + " atribusi (digabung ke kutipan)");
    if (c("equation")) parts.push(c("equation") + " persamaan");
    return parts.join(" · ") + (parts.length ? ". Ubah jenis lewat menu di kiri bila deteksi keliru." : "");
  }

  function renderPreview(card, key) {
    const p = pend(key);
    const box = card.querySelector(".preview");
    box.innerHTML = "";
    p.items.forEach((it, i) => {
      const row = document.createElement("div");
      row.className = "prow t-" + it.type + (it.level === 3 ? " l3" : "");
      const sel = document.createElement("select");
      const opts = isAbs(key) ? [["abstract", "Abstrak"], ["skip", "Lewati"]] : TYPE_OPTS;
      opts.forEach(([v, l]) => {
        if (v === "table" && it.type !== "table") return;
        if (it.type === "table" && !["table", "skip"].includes(v)) return;
        const o = document.createElement("option"); o.value = v; o.textContent = l; sel.appendChild(o);
      });
      sel.value = typeKey(it);
      sel.addEventListener("change", () => {
        p.overrides[i] = sel.value; reclassify(key);
        const open = state.open[key]; renderSections(); state.open[key] = open;
      });
      const txt = document.createElement("div");
      txt.className = "txt";
      const mAst = it.type === "equation" && it.math && it.math.ast && window.TplMath;
      if (mAst) txt.innerHTML = `<math>${TplMath.toMathML(it.math.ast)}</math>` + (it.math.number ? ` <span class="eqnum">(${esc(it.math.number)})</span>` : "");
      else txt.innerHTML = it.type === "abstract" && it.label ? "<b>" + esc(it.label) + " –</b> " + runsHtml(it.runs, 160) : it.type === "table" ? esc(`Tabel ${it.rows.length} baris × ${Math.max(...it.rows.map((r) => r.length))} kolom: ${it.rows[0].join(" | ")}`).slice(0, 200) : runsHtml(it.runs, 180);
      row.append(sel, txt);
      box.appendChild(row);
    });
  }

  function titleCase(s) { return E.titleCase(String(s).toLowerCase()); }

  function onPaste(ev, key, drop) {
    ev.preventDefault();
    const cd = ev.clipboardData || window.clipboardData;
    const clip = { html: cd.getData("text/html") || "", text: cd.getData("text/plain") || cd.getData("Text") || "" };
    const parsed = E.parseInput(clip, sec(key), state.profile);
    if (!parsed.blocks.length) { toast("Tidak ada teks yang terbaca dari clipboard.", "err"); return; }
    const p = pend(key);
    p.blocks = p.blocks.concat(parsed.blocks);
    p.images += parsed.images || 0;
    reclassify(key);
    state.open[key] = true;
    renderSections();
    const d = document.querySelector(`.drop[data-key="${CSS.escape(key)}"]`);
    if (d) { d.classList.add("flash"); d.textContent = `✓ ${parsed.blocks.length} blok ditambahkan — tempel lagi untuk menambah`; setTimeout(() => d.classList.remove("flash"), 1500); }
  }

  /* ---------------- Tempel keseluruhan ---------------- */
  function onWholePaste(ev) {
    ev.preventDefault();
    const cd = ev.clipboardData || window.clipboardData;
    const clip = { html: cd.getData("text/html") || "", text: cd.getData("text/plain") || cd.getData("Text") || "" };
    if (!clip.html && !clip.text.trim()) { toast("Clipboard kosong.", "err"); return; }
    splitWholeNow(clip, false);
  }
  function splitWholeNow(clip, quiet) {
    const r = E.splitWhole(clip, state.profile);
    if (!r.order.length) {
      state.whole = null; renderWhole();
      if (!quiet) toast("Judul bagian (INTRODUCTION, METHOD, …) tidak ditemukan. Pastikan judul bagian ditulis KAPITAL seperti di template.", "err", 8000);
      return;
    }
    state.wholeClip = clip;
    // seluruh tempelan bagian sebelumnya diganti dengan hasil pecahan ini
    state.profile.sections.forEach((x) => { state.pending[x.key] = null; });
    r.order.forEach((k) => { const p = pend(k); p.blocks = r.parts[k].blocks; p.images = 0; reclassify(k); });
    state.whole = r;
    renderWhole(); renderSections();
    const d = $("#wholeDrop");
    if (!quiet && d) { d.classList.add("flash"); d.textContent = `✓ Dipecah ke ${r.order.length} bagian — tempel lagi untuk mengganti`; setTimeout(() => d.classList.remove("flash"), 1500); }
  }
  function renderWhole() {
    const host = $("#wholeResult"), r = state.whole;
    $("#wholeActions").hidden = !r;
    if (!r) { host.innerHTML = ""; return; }
    const rows = state.profile.sections.map((s) => {
      const p = state.pending[s.key];
      if (!p || !p.items.length) return `<li class="wr miss"><span class="wt">${esc(s.title)}</span><span class="wn">tidak ada di tempelan</span></li>`;
      const its = p.items.filter((i) => i.type !== "skip"), c = (t) => its.filter((i) => i.type === t).length;
      const bits = [];
      if (s.kind === "references") bits.push(c("ref") + " referensi");
      else if (s.kind === "abstract") bits.push(fmtN(itemWords(its)) + " kata");
      else {
        bits.push(its.length + " blok", fmtN(itemWords(its)) + " kata");
        if (c("heading")) bits.push(c("heading") + " sub-heading");
        if (c("table")) bits.push(c("table") + " tabel");
        if (c("equation")) bits.push(c("equation") + " rumus");
      }
      return `<li class="wr ok"><span class="wt">${esc(s.title)}</span><span class="wn">${bits.join(" · ")}</span></li>`;
    }).join("");
    const notes = [];
    if (r.front) notes.push(`${r.front} baris sebelum judul bagian pertama (judul artikel, penulis, afiliasi) dilewati.`);
    r.unknown.forEach((u) => {
      const sec = u.key && state.profile.sections.find((x) => x.key === u.key);
      notes.push(sec ? `Judul "${u.title}" tidak ada di template → dijadikan sub-heading di ${sec.title}.` : `Judul "${u.title}" tidak ada di template → isinya dilewati.`);
    });
    if (r.images) notes.push(`${r.images} gambar diabaikan — sisipkan gambar langsung di Word.`);
    host.innerHTML = `<ul class="wlist">${rows}</ul>` + (notes.length ? `<div class="wnotes">${notes.map((n) => `<p>${esc(n)}</p>`).join("")}</div>` : "");
  }
  async function wholeInsert() {
    if (!state.whole) return;
    const prev = state.mode;
    state.mode = "section"; // tempel keseluruhan selalu di akhir tiap bagian
    try { await doInsert(state.profile.sections.map((s) => s.key)); } finally { state.mode = prev; }
    renderWhole();
  }
  /** Rapikan semua bagian yang ada di dokumen, satu per satu. */
  async function tidyAll() {
    if (!needWord()) return;
    setBusy(true);
    const host = $("#tidyResult");
    host.innerHTML = '<span class="muted">Merapikan…</span>';
    const rows = [], dups = [];
    let ok = 0, fail = 0, skipped = 0;
    try {
      await refreshScan();
      // hiasan template (mis. garis ungu di atas judul VOICE)
      if (state.profile.decor && state.profile.decor.titleRule) {
        try {
          const r = await WordOps.ensureTitleRule(state.profile);
          rows.push(`<div class="tr${r.reason ? " err" : ""}"><span>Judul artikel</span><span class="tn">${esc(r.reason || ((r.titleFormatted ? "dirapikan · " : "") + (r.added ? "garis ungu ditambahkan" : "garis ungu sudah ada")))}</span></div>`);
        } catch (e) { rows.push(`<div class="tr err"><span>Judul artikel</span><span class="tn">gagal: ${esc(errMsg(e))}</span></div>`); }
      }
      if (state.profile.decor && state.profile.decor.headerFooter) {
        try {
          const r = await WordOps.tidyHeaderFooter(state.profile);
          const bits = [];
          if (r.headers) bits.push(`header hlm. 2+ (${r.headers})`);
          if (r.footers) bits.push(`footer hlm. 2+ (${r.footers})`);
          if (r.firstRule) bits.push("garis ungu footer hlm. 1 ditambahkan"); else if (r.firstRulePresent) bits.push("garis ungu footer hlm. 1 sudah ada");
          rows.push(`<div class="tr"><span>Header & footer</span><span class="tn">${esc(bits.join(" · ") || "tidak ada yang diubah")}</span></div>`);
        } catch (e) { rows.push(`<div class="tr err"><span>Header & footer</span><span class="tn">gagal: ${esc(errMsg(e))}</span></div>`); }
      }
      for (const s of state.profile.sections) {
        if (s.kind === "abstract") {
          if (!(state.profile.abstract && state.profile.abstract.tidy) || !state.found[s.key]) continue;
          try {
            const r = await WordOps.reformatAbstract(state.profile);
            ok++;
            rows.push(`<div class="tr"><span>${esc(s.title)}</span><span class="tn">${esc(`${r.formatted} paragraf · ${r.labels} label` + (r.shadingUnsupported ? " · latar ungu perlu Word versi baru" : ""))}</span></div>`);
          } catch (e) { fail++; rows.push(`<div class="tr err"><span>${esc(s.title)}</span><span class="tn">gagal: ${esc(errMsg(e))}</span></div>`); }
          continue;
        }
        if (!state.found[s.key]) { skipped++; continue; }
        try {
          const r = await WordOps.reformatSection(s.key, state.profile);
          ok++;
          let d;
          if (s.kind === "references") {
            d = `${r.formatted - (r.dupRemoved || 0)} referensi` + (r.dupRemoved ? `, ${r.dupRemoved} ganda dihapus` + (r.renumbered ? `, ${r.citations} sitasi disesuaikan` : "") : "");
            (r.dupList || []).forEach((x) => dups.push(x));
          } else {
            const bits = [`${r.formatted} paragraf`];
            if (r.headings) bits.push(`${r.headings} sub-heading`);
            if (r.capsHeadings) bits.push(`${r.capsHeadings} judul kapital → sub-heading`);
            if (r.emptyRemoved) bits.push(`${r.emptyRemoved} baris kosong dibuang`);
            if (r.extraSections) bits.push(`${r.extraSections} judul tambahan diseragamkan`);
            if (r.tables) bits.push(`${r.tables} tabel`);
            if (r.quotes) bits.push(`${r.quotes} kutipan`);
            if (r.equations) bits.push(`${r.equations} rumus`);
            if (r.tableErrors) bits.push(`${r.tableErrors} tabel gagal`);
            d = bits.join(" · ");
          }
          rows.push(`<div class="tr"><span>${esc(s.title)}</span><span class="tn">${esc(d)}</span></div>`);
        } catch (e) {
          fail++;
          rows.push(`<div class="tr err"><span>${esc(s.title)}</span><span class="tn">gagal: ${esc(errMsg(e))}</span></div>`);
        }
      }
      host.innerHTML = rows.join("") + (dups.length ? `<details><summary>${dups.length} referensi ganda yang dihapus</summary>${dups.map((x) => `<p>${esc(x)}…</p>`).join("")}</details>` : "");
      toast(ok ? `✓ ${ok} bagian dirapikan${fail ? `, ${fail} gagal` : ""}${dups.length ? `, ${dups.length} referensi ganda dihapus` : ""}.` + (skipped ? ` ${skipped} bagian tidak ada di dokumen.` : "") : "Tidak ada bagian template yang ditemukan di dokumen.", fail || !ok ? "err" : "ok", 7000);
    } catch (e) { host.innerHTML = ""; toast("Gagal merapikan: " + errMsg(e), "err"); }
    finally { setBusy(false); }
  }
  function initWhole() {
    $("#tidyAll").addEventListener("click", tidyAll);
    const d = $("#wholeDrop");
    d.addEventListener("paste", onWholePaste);
    d.addEventListener("keydown", (ev) => { if (!(ev.ctrlKey || ev.metaKey) && ev.key.length === 1) ev.preventDefault(); });
    d.addEventListener("drop", (ev) => ev.preventDefault());
    $("#wholeInsert").addEventListener("click", wholeInsert);
    $("#wholeReview").addEventListener("click", () => { const t = $("#perSection"); if (t && t.scrollIntoView) t.scrollIntoView({ behavior: "smooth", block: "start" }); });
    $("#wholeClear").addEventListener("click", () => {
      state.profile.sections.forEach((x) => { state.pending[x.key] = null; });
      state.whole = null; state.wholeClip = null;
      $("#wholeDrop").textContent = "Klik di sini lalu tekan Ctrl+V (⌘V) untuk menempel seluruh artikel";
      renderWhole(); renderSections();
    });
  }

  /* ---------------- aksi Word ---------------- */
  async function doInsert(keys) {
    if (!needWord()) return;
    const todo = keys.filter((k) => pend(k).items.some((i) => i.type !== "skip"));
    if (!todo.length) { toast("Belum ada isi yang ditempel."); return; }
    if (state.mode === "cursor" && todo.length > 1) { toast("Mode kursor hanya untuk satu bagian sekaligus. Pilih 'Akhir bagian'.", "err"); return; }
    setBusy(true);
    try {
      let last = null, total = 0, eqText = 0, afNo = false;
      for (const k of todo) {
        const items = pend(k).items;
        if (isAbs(k)) {
          const r = await WordOps.insertAbstract(items, state.profile, state.mode);
          if (r.backup) state.backup[k] = r.backup;
          total += r.inserted;
          const lim = +state.profile.limits.abstractWords || 0;
          if (lim && r.words > lim) toast(`Abstrak ${fmtN(r.words)} kata — melebihi batas ${fmtN(lim)}.`, "err");
          state.pending[k] = null;
          if (todo.length === 1) { await refreshScan(); renderSections(); toast(`✓ Abstrak diganti (${fmtN(r.words)} kata${lim ? " / " + fmtN(lim) : ""}). Abstrak lama bisa dikembalikan.`, lim && r.words > lim ? "err" : "ok", 6000); return; }
          continue;
        }
        last = await WordOps.insertSection(k, items, state.profile, state.mode);
        total += last.inserted; eqText += last.eqFallback || 0; if (last.autofitUnsupported) afNo = true;
        if (last.missingStyles && last.missingStyles.length) toast("Gaya tidak ditemukan, dipakai Normal: " + last.missingStyles.join(", "), "err");
        state.pending[k] = null;
      }
      await refreshScan();
      renderSections();
      const c = last.count;
      const over = c.limit && c.total > c.limit;
      toast(`✓ ${total} blok disisipkan. Total isi ${fmtN(c.total)}${c.limit ? " / " + fmtN(c.limit) : ""} kata${over ? " — MELEBIHI BATAS" : ""}.`
        + (afNo ? " AutoFit to contents belum didukung Word versi ini — lebar tabel dibiarkan (atur lewat Layout → AutoFit)." : "")
        + (eqText ? ` ${eqText} rumus ditolak Word sebagai persamaan dan disisipkan sebagai teks — blok barisnya lalu pakai Rumus → "Ubah teks terpilih jadi rumus".` : ""), over || eqText ? "err" : "ok", eqText ? 10000 : 6000);
      if (!$("#tab-words").classList.contains("hidden")) renderCounts(c);
    } catch (e) {
      console.error(e);
      toast("Gagal menyisipkan: " + errMsg(e), "err");
    } finally { setBusy(false); }
  }

  /** Hapus isi bagian di dokumen (judul tetap). */
  async function doWipe(keys) {
    if (!needWord()) return;
    await refreshScan();
    const targets = keys.filter((k) => state.found[k]);
    if (!targets.length) { toast("Judul bagian tidak ditemukan di dokumen."); return; }
    const words = targets.reduce((a, k) => {
      const r = state.lastCount && state.lastCount.sections.find((x) => x.key === k);
      return a + (r ? r.words : 0);
    }, 0);
    const names = targets.map((k) => sec(k).title).join(", ");
    const msg = targets.length === 1 && isAbs(targets[0])
      ? "Kosongkan teks abstrak di dokumen? Judul ABSTRACT dan isi kotak lain (keywords, article history) tidak berubah."
      : targets.length === 1
      ? `Hapus SEMUA isi ${names} di dokumen (±${fmtN(words)} kata, termasuk sub-heading, tabel & gambar)? Judul bagian tetap ada.`
      : `Hapus SEMUA isi ${targets.length} bagian (${names}) — ±${fmtN(words)} kata, termasuk tabel & gambar? Judul-judul bagian tetap ada.`;
    if (!(await ask(msg, null, { ok: "Hapus", danger: true }))) return;
    setBusy(true);
    try {
      let total = 0;
      // dari bagian paling bawah ke atas
      const order = state.profile.sections.map((x) => x.key).filter((k) => targets.includes(k)).reverse();
      for (const k of order) {
        const r = isAbs(k) ? await WordOps.clearAbstract(state.profile) : await WordOps.clearSection(k, state.profile);
        if (r.ooxml) state.backup[k] = r.ooxml;
        total += r.deleted;
      }
      await refreshScan();
      renderSections();
      toast(total ? `✓ Isi dihapus (${total} paragraf). Bisa dipulihkan dengan "Kembalikan" atau Ctrl+Z.` : "Bagian sudah kosong.", total ? "ok" : "", 6000);
    } catch (e) { toast("Gagal menghapus: " + errMsg(e), "err"); } finally { setBusy(false); }
  }

  async function doRestore(key) {
    if (!needWord() || !state.backup[key]) return;
    setBusy(true);
    try {
      if (isAbs(key)) await WordOps.restoreAbstract(state.backup[key], state.profile);
      else await WordOps.restoreSection(key, state.backup[key], state.profile);
      delete state.backup[key];
      await refreshScan(); renderSections();
      toast("✓ Isi " + sec(key).title + " dikembalikan.", "ok");
    } catch (e) { toast("Gagal mengembalikan: " + errMsg(e) + ". Coba Ctrl+Z.", "err"); } finally { setBusy(false); }
  }

  async function doReformat(key) {
    if (!needWord()) return;
    setBusy(true);
    try {
      if (isAbs(key)) {
        const a = await WordOps.reformatAbstract(state.profile);
        toast(`✓ Abstrak dirapikan: ${a.formatted} paragraf, ${a.labels} label.` + (a.shadingUnsupported ? " Latar paragraf belum didukung Word versi ini." : ""), "ok", 5000);
        return;
      }
      const r = await WordOps.reformatSection(key, state.profile);
      if (sec(key) && sec(key).kind === "references") {
        toast(`✓ ${r.formatted - (r.dupRemoved || 0)} referensi dirapikan.` + (r.dupRemoved ? ` ${r.dupRemoved} referensi ganda dihapus${r.renumbered ? `, nomor diurutkan ulang dan ${r.citations} sitasi di teks disesuaikan` : ""}.` : " Tidak ada referensi ganda."), "ok", r.dupRemoved ? 9000 : 5000);
        return;
      }
      const warn = r.tableErrors || r.equationErrors || r.mathType;
      toast(`✓ ${r.formatted} paragraf dirapikan (${r.headings} sub-heading${r.emptyRemoved ? `, ${r.emptyRemoved} baris kosong dibuang` : ""}${r.quotes ? `, ${r.quotes} kutipan` : ""}${r.tables ? `, ${r.tables} tabel` : ""}${r.equations ? `, ${r.equations} rumus diubah jadi persamaan Word` : ""}${r.inlineMath ? `, ${r.inlineMath} rumus dalam kalimat dirapikan` : ""}).`
        + (r.tableErrors ? ` ${r.tableErrors} tabel gagal dirapikan (mungkin sel gabungan rumit).` : "")
        + (r.autofitUnsupported ? " AutoFit to contents belum didukung Word versi ini — lebar tabel dibiarkan." : "")
        + (r.equationErrors ? ` ${r.equationErrors} rumus gagal diubah — coba blok barisnya lalu pakai tab Rumus.` : "")
        + (r.mathType ? ` ${r.mathType} rumus berupa objek MathType/Equation 3.0 — tidak bisa diubah otomatis; klik dua kali objeknya lalu simpan ulang sebagai persamaan Word.` : ""), warn ? "err" : "ok", warn ? 9000 : 5000);
    } catch (e) { toast(errMsg(e), "err"); } finally { setBusy(false); }
  }

  async function doUndo() {
    if (!needWord()) return;
    try {
      const ok = await WordOps.undoLast();
      toast(ok ? "✓ Sisipan terakhir dihapus." : "Tidak ada sisipan yang bisa dihapus.", ok ? "ok" : "");
      await refreshScan(); renderSections();
    } catch (e) { toast(errMsg(e), "err"); }
  }

  function setBusy(b) {
    document.querySelectorAll("button").forEach((x) => {
      if (b) { x.dataset.wasDisabled = x.disabled ? "1" : ""; x.disabled = true; }
      else if (x.dataset.wasDisabled !== undefined) { x.disabled = x.dataset.wasDisabled === "1"; delete x.dataset.wasDisabled; }
    });
    document.body.style.cursor = b ? "progress" : "";
  }

  async function refreshScan() {
    if (!state.inWord) return;
    try { const r = await WordOps.scan(state.profile); state.found = r.found; state.lastCount = r.count; } catch (e) { console.warn(e); }
  }

  /* ---------------- hitung kata ---------------- */
  async function recount() {
    renderLimits();
    if (!state.inWord) { renderCounts(null); return; }
    try { state.lastCount = await WordOps.countWords(state.profile); renderCounts(state.lastCount); }
    catch (e) { toast(errMsg(e), "err"); }
  }

  /** Aturan hitung kata — tersimpan per profil jurnal. */
  function renderLimits() {
    const L = state.profile.limits;
    L.excludeKeys = L.excludeKeys || [];
    const host = $("#limitSettings");
    const unset = !L.bodyWords && !L.abstractWords && !L.minBodyWords;
    const num = (k, label, step) => `<label for="lim_${k}">${label}</label><input type="number" min="0" step="${step}" id="lim_${k}" data-k="${k}" value="${+L[k] || 0}">`;
    const chk = (id, label, on, attrs) => `<label for="${id}">${label}</label><input type="checkbox" id="${id}" ${attrs} ${on ? "checked" : ""}>`;
    host.innerHTML = `<fieldset class="limits"><details ${unset || state.limitsOpen ? "open" : ""}>
      <summary>Aturan hitung kata · ${esc(state.store.active.split(" (")[0])}</summary>
      <div class="fgrid">
        ${num("bodyWords", "Maksimal kata isi", 100)}
        ${num("minBodyWords", "Minimal kata isi", 100)}
        ${num("abstractWords", "Maksimal kata abstrak", 10)}
        <div class="fdesc">0 = tidak dibatasi. Isi sesuai ketentuan jurnal; tersimpan untuk profil ini saja.</div>
        ${chk("lim_tables", "Teks di dalam tabel ikut dihitung", L.countTables, 'data-b="countTables"')}
        <div class="subhead">Bagian yang ikut dihitung</div>
        ${state.profile.sections.filter((s) => s.kind !== "abstract").map((s) => {
          const on = s.kind === "references" ? L.countReferences : !L.excludeKeys.includes(s.key);
          return chk("lim_s_" + s.key, esc(s.title), on, `data-sec="${esc(s.key)}" data-ref="${s.kind === "references" ? 1 : ""}"`);
        }).join("")}
      </div></details></fieldset>
      ${unset ? '<p class="warnline">Batas kata untuk jurnal ini belum diatur.</p>' : ""}`;
    host.querySelector("details").addEventListener("toggle", (e) => { state.limitsOpen = e.target.open; });
    host.querySelectorAll("input").forEach((inp) => inp.addEventListener("change", () => {
      if (inp.dataset.k) L[inp.dataset.k] = Math.max(0, parseInt(inp.value, 10) || 0);
      else if (inp.dataset.b) L[inp.dataset.b] = inp.checked;
      else if (inp.dataset.sec) {
        if (inp.dataset.ref) L.countReferences = inp.checked;
        else {
          L.excludeKeys = L.excludeKeys.filter((k) => k !== inp.dataset.sec);
          if (!inp.checked) L.excludeKeys.push(inp.dataset.sec);
        }
      }
      state.limitsOpen = true;
      saveStore();
      recount();
    }));
  }

  function renderCounts(c) {
    const T = $("#wordTotals"), W = $("#wordTable");
    if (!c) { T.innerHTML = '<p class="hint">Buka di Word untuk menghitung kata dokumen.</p>'; W.innerHTML = ""; return; }
    const card = (label, n, lim, min) => {
      const over = lim && n > lim, under = min && n < min;
      const pct = lim ? Math.min(100, (n / lim) * 100) : 0;
      let info = lim ? "/ " + fmtN(lim) + " kata" : "kata";
      if (over) info += " · lebih " + fmtN(n - lim);
      else if (lim) info += " · sisa " + fmtN(lim - n);
      if (under) info += " · kurang " + fmtN(min - n) + " dari minimal " + fmtN(min);
      return `<div class="total-card ${over ? "over" : under ? "under" : ""}"><div class="of">${label}</div>
        <div><span class="big">${fmtN(n)}</span> <span class="of">${info}</span></div>
        ${lim ? `<div class="bar ${over ? "over" : ""}"><span style="width:${pct}%"></span></div>` : ""}</div>`;
    };
    T.innerHTML = card("Isi artikel (bagian yang dicentang)", c.total, c.limit, c.minLimit) + card("Abstrak", c.abstract, c.abstractLimit, 0);
    W.innerHTML = `<table class="wtable">${c.sections.map((s) => `<tr class="${s.counted ? "" : "nc"}"><td>${esc(s.title)}</td><td class="n">${fmtN(s.words)}</td></tr>`).join("")}</table>
      ${c.sections.length ? "" : '<p class="hint">Belum ada judul bagian yang dikenali di dokumen.</p>'}`;
  }

  /* ---------------- cek kesesuaian ---------------- */
  function renderCheckSettings() {
    const P = state.profile;
    P.check = Object.assign({ maxMonths: 3, minDays: 0, requireRevised: true }, P.check || {});
    P.journal = Object.assign({ name: "", abbrev: "" }, P.journal || {});
    const host = $("#checkSettings");
    host.innerHTML = `<fieldset class="limits"><details ${state.checkOpen ? "open" : ""}>
      <summary>Aturan cek · ${esc(state.store.active.split(" (")[0])}</summary>
      <div class="fgrid">
        <label for="ck_journal" class="full">Nama jurnal (untuk dicocokkan dengan cite)</label>
        <input type="text" id="ck_journal" class="full" value="${esc(P.journal.name)}">
        <label for="ck_max">Maks. Received → Accepted (bulan)</label><input type="number" id="ck_max" min="0" step="1" value="${+P.check.maxMonths || 0}">
        <label for="ck_min">Min. Received → Accepted (hari)</label><input type="number" id="ck_min" min="0" step="1" value="${+P.check.minDays || 0}">
        <label for="ck_rev">Tanggal Revised wajib ada</label><input type="checkbox" id="ck_rev" ${P.check.requireRevised ? "checked" : ""}>
        <div class="fdesc">0 bulan = jarak tidak dibatasi. Tersimpan untuk profil jurnal ini.</div>
      </div></details></fieldset>`;
    host.querySelector("details").addEventListener("toggle", (e) => { state.checkOpen = e.target.open; });
    const save = () => {
      P.journal.name = $("#ck_journal").value.trim();
      P.check.maxMonths = Math.max(0, parseInt($("#ck_max").value, 10) || 0);
      P.check.minDays = Math.max(0, parseInt($("#ck_min").value, 10) || 0);
      P.check.requireRevised = $("#ck_rev").checked;
      saveStore();
      if (state.lastMeta) renderCheck(TplCheck.run(state.lastMeta, state.profile));
    };
    host.querySelectorAll("input").forEach((i) => i.addEventListener("change", save));
  }

  async function runCheck() {
    if (!needWord()) return;
    setBusy(true);
    try {
      state.lastMeta = await WordOps.collectMeta(state.profile);
      renderCheck(TplCheck.run(state.lastMeta, state.profile));
    } catch (e) { toast("Gagal memeriksa: " + errMsg(e), "err"); } finally { setBusy(false); }
  }

  function renderCheck(res) {
    const F = res.findings;
    const n = (l) => F.filter((f) => f.level === l).length;
    $("#checkSummary").innerHTML = `<div class="chips">
      <span class="chip error">✕ ${n("error")} perlu diperbaiki</span>
      <span class="chip warn">⚠ ${n("warn")} perlu dicek</span>
      <span class="chip ok">✓ ${n("ok")} sesuai</span></div>`;
    const ICON = { ok: "✓", warn: "!", error: "✕", info: "i" };
    const order = { error: 0, warn: 1, info: 2, ok: 3 };
    const groups = [...new Set(F.map((f) => f.group))];
    const p = res.parsed, c = p.cite || {};
    const H = p.history || {};
    const hd = (k) => (H[k] ? esc(H[k].text) + (H[k].date && !H[k].date.invalid ? ` <span class="of">(${TplCheck.fmtDate(H[k].date)})</span>` : "") : "—");
    $("#checkResults").innerHTML = groups.map((g) => {
      const list = F.filter((f) => f.group === g).sort((a, b) => order[a.level] - order[b.level]);
      const bad = list.filter((f) => f.level === "error" || f.level === "warn").length;
      return `<section class="cgroup"><h4>${esc(g)}<span class="cnt">${bad ? bad + " temuan" : "aman"}</span></h4>${list.map((f) =>
        `<div class="finding ${f.level}"><span class="ic">${ICON[f.level]}</span><div><div class="ft">${esc(f.title)}</div>${f.detail ? `<div class="fd">${esc(f.detail)}</div>` : ""}</div></div>`).join("")}</section>`;
    }).join("") + `<section class="cgroup"><details><summary style="padding:8px 10px;font-weight:600;font-size:12.5px;cursor:pointer">Data yang terbaca dari dokumen</summary>
      <table class="parsed"><tbody>
        <tr><td>Judul</td><td>${esc(p.title || "—")}</td></tr>
        <tr><td>Penulis</td><td>${esc(p.authors.join("; ") || "—")}</td></tr>
        <tr><td>Cite: penulis</td><td>${esc(c.authorsStr || "—")}</td></tr>
        <tr><td>Cite: judul</td><td>${esc(c.title || "—")}</td></tr>
        <tr><td>Cite: jurnal</td><td>${esc(c.journal || "—")}</td></tr>
        <tr><td>Cite: vol(no), hlm</td><td>${esc((c.volume || "—") + "(" + (c.issue || "—") + "), " + (c.pageStart || "—") + "–" + (c.pageEnd || "—"))}</td></tr>
        <tr><td>Cite: DOI</td><td>${esc(c.doi || "—")}</td></tr>
        <tr><td>Header</td><td>${p.issue ? esc(`Vol. ${p.issue.volume}, No. ${p.issue.issue} ${p.issue.monthText || ""} ${p.issue.year || ""}`) : "—"}${p.headerDoi ? "<br>" + esc(p.headerDoi) : ""}</td></tr>
        <tr><td>Halaman awal</td><td>${p.startPage || "tidak terbaca"}</td></tr>
        <tr><td>Received</td><td>${hd("received")}</td></tr>
        <tr><td>Revised</td><td>${hd("revised")}</td></tr>
        <tr><td>Accepted</td><td>${hd("accepted")}</td></tr>
      </tbody></table></details></section>`;
  }

  /* ---------------- editor template ---------------- */
  const ALIGN = [["Left", "Kiri"], ["Centered", "Tengah"], ["Right", "Kanan"], ["Justified", "Justify"]];
  const paraFields = (opt) => [
    ["size", "Ukuran font (pt)", "number", { step: 0.5, min: 6 }],
    ...(opt.bold ? [["bold", "Tebal (bold)", "bool"], ["italic", "Miring (italic)", "bool"]] : []),
    ...(opt.caps ? [["caps", "HURUF KAPITAL", "bool"]] : []),
    ["align", "Perataan", "select", { options: ALIGN }],
    ...(opt.indent ? [["firstIndentCm", "Indentasi baris pertama (cm)", "number", { step: 0.01 }]] : []),
    ...(opt.hanging ? [["hangingCm", "Indentasi gantung / hanging (cm)", "number", { step: 0.01 }]] : []),
    ["before", "Spasi sebelum (pt)", "number", { step: 1, min: 0 }],
    ["after", "Spasi sesudah (pt)", "number", { step: 1, min: 0 }],
    ["line", "Spasi baris (1 = tunggal)", "number", { step: 0.05, min: 0.5 }],
    ["style", "Gaya Word (style)", "text", { desc: "Biarkan Normal kecuali jurnal memakai gaya khusus; tulis persis seperti di Word." }],
  ];
  const GROUPS = [
    { title: "Umum", fields: [
      ["font", "Font", "text"], ["color", "Warna teks", "color"],
      ["layout.blankBeforeSection", "Sisakan baris kosong sebelum judul bagian berikutnya", "bool"],
      ["layout.ensureBlankBeforeSection", "Rapikan: tambahkan baris kosong sebelum judul bagian bila belum ada", "bool"],
    ] },
    { title: "Judul bagian (INTRODUCTION, METHOD, …)", prefix: "sectionHeading", fields: paraFields({ bold: true, caps: true }) },
    { title: "Sub-heading tingkat 2", prefix: "h2", fields: paraFields({ bold: true }) },
    { title: "Sub-heading tingkat 3", prefix: "h3", fields: paraFields({ bold: true }) },
    { title: "Paragraf isi", prefix: "body", fields: paraFields({ indent: true }) },
    { title: "Caption tabel & gambar", prefix: "caption", fields: [["labelBold", "Label \"Table 1.\" tebal", "bool"], ...paraFields({})] },
    { title: "Catatan tabel (Note.)", prefix: "note", fields: [["labelItalic", "Label \"Note.\" miring", "bool"], ["labelBold", "Label \"Note.\" tebal", "bool"], ["italic", "Seluruh catatan miring", "bool"], ["sigBold", "Catatan signifikansi (**p < .01) tebal", "bool"], ...paraFields({})] },
    { title: "Abstrak", prefix: "abstract", fields: [
      ["size", "Ukuran font (pt)", "number", { step: 0.5, min: 6 }],
      ["italic", "Miring (italic)", "bool"],
      ["align", "Perataan", "select", { options: ALIGN }],
      ["before", "Spasi sebelum (pt)", "number", { step: 1, min: 0 }],
      ["after", "Spasi sesudah (pt)", "number", { step: 1, min: 0 }],
      ["line", "Spasi baris (1 = tunggal)", "number", { step: 0.01, min: 0.5 }],
      ["labelBold", "Label abstrak terstruktur bold (Purpose – …)", "bool"],
      ["sepBold", "Pemisah label ( – ) ikut bold", "bool"],
      ["color", "Warna teks abstrak", "color"],
      ["shading", "Latar paragraf abstrak (#RRGGBB, kosong = biarkan)", "text"],
      ["headingColor", "Warna judul ABSTRACT (kosong = biarkan)", "text"],
      ["headingSize", "Ukuran judul ABSTRACT (pt, 0 = biarkan)", "number", { step: 0.5, min: 0 }],
      ["tidy", "Ikut dirapikan oleh \"Rapikan seluruh dokumen\"", "bool"],
      ["labelSep", "Pemisah label (kosong = ikuti tempelan)", "text", { desc: "Contoh: \" – \" (AIEDS) atau \": \"" }],
      ["joinLabeled", "Komponen terstruktur", "select", { options: [["linebreak", "1 paragraf, dipisah line break"], ["paragraphs", "Paragraf terpisah"]] }],
      ["labels", "Label yang dikenali (pisahkan koma)", "list"],
    ] },
    { title: "Kutipan langsung (wawancara)", prefix: "quote", fields: [
      ["minBlockWords", "Kutipan blok bila ≥ … kata (APA: 40)", "number", { step: 1, min: 0 }],
      ["removeMarks", "Hapus tanda kutip pada kutipan blok (APA)", "bool"],
      ["attribution", "Atribusi partisipan", "select", { options: [["paren", "Dalam kurung setelah kutipan (APA)"], ["keep", "Biarkan seperti tempelan"]] }],
      ["mergeAttribution", "Gabungkan baris atribusi terpisah ke kutipan", "bool"],
      ["italic", "Miring (italic) — APA: tidak", "bool"],
      ["leftCm", "Indentasi kiri (cm)", "number", { step: 0.01, min: 0 }],
      ["rightCm", "Indentasi kanan (cm)", "number", { step: 0.01, min: 0 }],
      ...paraFields({}),
    ] },
    { title: "Rumus / persamaan", prefix: "equation", fields: [
      ["autoConvert", "Ubah baris rumus yang ditempel jadi persamaan Word", "bool", { desc: "Contoh: \"Y = β0 + β1X1 + ε (1)\" menjadi persamaan asli. Rumus dari Word/ChatGPT/Wikipedia selalu diubah." }],
      ["numbering", "Penomoran", "select", { options: [["tab", "(1) rata kanan (tab)"], ["after", "(1) langsung setelah rumus"], ["native", "Penomoran Word 365 (#)"], ["none", "Tanpa nomor"]] }],
      ["align", "Posisi rumus", "select", { options: [["Centered", "Tengah"], ["Left", "Kiri"]] }],
      ["textWidthCm", "Lebar area teks (cm) — cadangan bila tidak terbaca dari dokumen", "number", { step: 0.01, min: 5 }],
      ["size", "Ukuran rumus (pt)", "number", { step: 0.5, min: 6 }],
      ["before", "Spasi sebelum (pt)", "number", { step: 1, min: 0 }],
      ["after", "Spasi sesudah (pt)", "number", { step: 1, min: 0 }],
    ] },
    { title: "Tabel yang ditempel", prefix: "table", fields: [
      ["cellAlign", "Perataan isi sel", "select", { options: [["Auto", "Otomatis (angka di tengah, teks rata kiri-kanan)"], ...ALIGN] }],
      ["headerAlign", "Perataan judul kolom (kosong = ikut isi)", "select", { options: [["", "Ikut isi sel"], ...ALIGN] }],
      ["cellBefore", "Spasi sebelum di sel (pt)", "number", { step: 1, min: 0 }],
      ["cellAfter", "Spasi sesudah di sel (pt)", "number", { step: 1, min: 0 }],
      ["size", "Ukuran font tabel (pt)", "number", { step: 0.5 }], ["headerBold", "Baris judul tebal", "bool"],
      ["apaBorders", "Garis gaya APA (atas, bawah, bawah judul)", "bool"], ["firstColLeft", "Kolom pertama rata kiri", "bool"],
      ["autoFit", "Lebar tabel", "select", { options: [["content", "AutoFit to contents"], ["window", "AutoFit to window (selebar halaman)"], ["none", "Biarkan"]] }],
      ["repeatHeader", "Ulangi baris judul kolom di tiap halaman (Repeat as header row)", "bool"],
      ["align", "Posisi tabel", "select", { options: [["Centered", "Tengah"], ["Left", "Kiri"]] }],
    ] },
    { title: "Referensi", prefix: "references", fields: [
      ...paraFields({ hanging: true }),
      ["citeStyle", "Gaya referensi", "select", { options: [["apa", "APA (Nama, A. (2020). …)"], ["ieee", "IEEE bernomor ([1] A. Nama, \"Judul,\" …)"]] }],
      ["autoItalic", "Italic otomatis (APA: nama jurnal + volume / judul buku; IEEE: nama jurnal / judul buku) bila tempelan tanpa italic", "bool"],
      ["linkDoi", "Jadikan DOI/URL hyperlink", "bool"],
      ["doiFormat", "Penulisan DOI", "select", { options: [["url", "https://doi.org/10.… (APA)"], ["keep", "Biarkan seperti tempelan (doi: 10.…)"]] }],
      ["stripNumbering", "Hapus penomoran [1] / 1. (matikan untuk IEEE)", "bool"],
      ["sort", "Urutkan A–Z (yang ditempel)", "bool"],
    ] },
    { title: "Deteksi otomatis", prefix: "detect", fields: [
      ["maxHeadingWords", "Maks. kata untuk sub-heading", "number", { step: 1, min: 3 }],
      ["stripHeadingNumbers", "Hapus nomor heading (2.1, A.)", "bool"],
      ["titleCaseHeadings", "Ubah sub-heading ke Title Case", "bool"],
      ["capsSubheadings", "Judul KAPITAL lain di dalam IMRAD", "select", { options: [["", "Biarkan"], ["sentence", "Jadikan sub-heading (huruf kalimat)"]] }],
      ["keepItalic", "Pertahankan italic dari tempelan", "bool"],
      ["keepBold", "Pertahankan bold di dalam paragraf", "bool"],
      ["keepSupSub", "Pertahankan superscript/subscript", "bool"],
      ["mergeBrokenLines", "Sambung baris terputus (salinan PDF)", "bool"],
      ["detectQuotes", "Kenali kutipan langsung (diawali tanda kutip “…”)", "bool"],
      ["requireCapsSectionTitle", "Judul bagian di dokumen ditulis KAPITAL", "bool", { desc: "Membedakan judul bagian RESULTS dari sub-heading Results." }],
    ] },
  ];

  const getPath = (o, p) => p.split(".").reduce((a, k) => (a == null ? a : a[k]), o);
  const setPath = (o, p, v) => { const ks = p.split("."); let a = o; ks.slice(0, -1).forEach((k) => (a = a[k] = a[k] || {})); a[ks[ks.length - 1]] = v; };

  function renderTemplate() {
    const sel = $("#profileSelect");
    const opts = Object.keys(state.store.profiles).map((n) => `<option ${n === state.store.active ? "selected" : ""}>${esc(n)}</option>`).join("");
    sel.innerHTML = opts;
    $("#journalSelect").innerHTML = opts;
    const form = $("#templateForm");
    form.innerHTML = "";
    GROUPS.forEach((g, gi) => {
      const fs = document.createElement("fieldset");
      const det = document.createElement("details");
      if (gi === 0) det.open = true;
      det.innerHTML = `<summary>${esc(g.title)}</summary>`;
      const grid = document.createElement("div");
      grid.className = "fgrid";
      g.fields.forEach(([k, label, type, opt]) => {
        opt = opt || {};
        const path = g.prefix ? g.prefix + "." + k : k;
        const id = "f_" + path.replace(/\./g, "_");
        const val = getPath(state.profile, path);
        const lab = document.createElement("label"); lab.htmlFor = id; lab.textContent = label;
        let inp;
        if (type === "select") {
          inp = document.createElement("select");
          opt.options.forEach(([v, l]) => { const o = document.createElement("option"); o.value = v; o.textContent = l; inp.appendChild(o); });
          inp.value = val;
        } else {
          inp = document.createElement("input");
          inp.type = type === "bool" ? "checkbox" : type;
          if (type === "list") inp.type = "text";
          if (type === "bool") inp.checked = !!val; else inp.value = val == null ? "" : Array.isArray(val) ? val.join(", ") : val;
          if (opt.step) inp.step = opt.step;
          if (opt.min != null) inp.min = opt.min;
        }
        inp.id = id;
        inp.addEventListener("change", () => {
          let v = type === "bool" ? inp.checked : type === "number" ? parseFloat(inp.value) : type === "list" ? inp.value.split(",").map((x) => x.trim()).filter(Boolean) : inp.value;
          if (type === "number" && isNaN(v)) v = 0;
          setPath(state.profile, path, v);
          saveStore();
          Object.keys(state.pending).forEach((key) => state.pending[key] && reclassify(key));
          renderSections();
        });
        grid.append(lab, inp);
        if (opt.desc) { const d = document.createElement("div"); d.className = "fdesc"; d.textContent = opt.desc; grid.appendChild(d); }
      });
      det.appendChild(grid);
      fs.appendChild(det);
      form.appendChild(fs);
    });
    form.appendChild(renderSectionEditor());
  }

  function renderSectionEditor() {
    const fs = document.createElement("fieldset");
    const det = document.createElement("details");
    det.innerHTML = "<summary>Daftar bagian artikel</summary>";
    const box = document.createElement("div");
    box.className = "secedit";
    const list = state.profile.sections;
    list.forEach((s, i) => {
      const el = document.createElement("div");
      el.className = "secitem";
      el.innerHTML = `
        <span class="lab">Judul di dokumen</span><input type="text" data-f="title" value="${esc(s.title)}">
        <span class="lab">Nama lain (pisahkan koma)</span><input type="text" data-f="aliases" value="${esc((s.aliases || []).join(", "))}">
        <span class="lab">Sub-heading tingkat 2 khusus (mis. Results, Discussion)</span><input type="text" data-f="majors" value="${esc((s.majorSubheadings || []).join(", "))}">
        <span class="lab">Ukuran judul bagian ini (pt) — kosong = ikut pengaturan umum</span><input type="number" step="0.5" min="6" data-f="hsize" value="${s.heading && s.heading.size ? s.heading.size : ""}">
        <div class="tools">${s.kind === "abstract" ? '<span class="lab">Abstrak (mengganti isi kotak abstrak)</span>' : `<label><input type="checkbox" data-f="refs" ${s.kind === "references" ? "checked" : ""}> Bagian referensi</label>`}
          <span><button type="button" class="icon-btn" data-a="up" title="Naik">↑</button> <button type="button" class="icon-btn" data-a="down" title="Turun">↓</button> <button type="button" class="icon-btn" data-a="del" title="Hapus">✕</button></span></div>`;
      el.querySelectorAll("input").forEach((inp) => inp.addEventListener("change", () => {
        const f = inp.dataset.f;
        if (f === "title") s.title = inp.value.trim() || s.title;
        if (f === "aliases") s.aliases = inp.value.split(",").map((x) => x.trim()).filter(Boolean);
        if (f === "majors") s.majorSubheadings = inp.value.split(",").map((x) => x.trim()).filter(Boolean);
        if (f === "hsize") { const v = parseFloat(inp.value); if (v > 0) s.heading = Object.assign({}, s.heading, { size: v }); else if (s.heading) delete s.heading.size; }
        if (f === "refs") { if (inp.checked) s.kind = "references"; else delete s.kind; }
        saveStore(); renderSections();
      }));
      el.querySelectorAll("button").forEach((b) => b.addEventListener("click", () => {
        const a = b.dataset.a;
        if (a === "del") { ask(`Hapus bagian ${s.title}?`).then((ok) => { if (!ok) return; list.splice(i, 1); saveStore(); renderTemplate(); renderSections(); }); return; }
        if (a === "up" && i > 0) [list[i - 1], list[i]] = [list[i], list[i - 1]];
        if (a === "down" && i < list.length - 1) [list[i + 1], list[i]] = [list[i], list[i + 1]];
        saveStore(); renderTemplate(); renderSections();
        $("#templateForm details:last-of-type").open = true;
      }));
      box.appendChild(el);
    });
    const add = document.createElement("button");
    add.type = "button"; add.className = "btn small"; add.textContent = "+ Tambah bagian";
    add.addEventListener("click", () => {
      const key = "s" + Date.now().toString(36);
      list.splice(Math.max(0, list.findIndex((x) => x.kind === "references")), 0, { key, title: "NEW SECTION", aliases: [] });
      saveStore(); renderTemplate(); renderSections();
      $("#templateForm details:last-of-type").open = true;
    });
    box.appendChild(add);
    det.appendChild(box); fs.appendChild(det);
    return fs;
  }

  // Dialog sendiri — window.confirm/prompt diblokir di Office
  function ask(title, defVal, opt) {
    opt = opt || {};
    return new Promise((resolve) => {
      const d = $("#askDialog"), inp = $("#askInput");
      $("#askTitle").textContent = title;
      $("#askOk").textContent = opt.ok || "OK";
      $("#askOk").classList.toggle("danger-solid", !!opt.danger);
      inp.classList.toggle("hidden", defVal == null);
      inp.value = defVal == null ? "" : defVal;
      const done = (v) => { d.close(); $("#askOk").onclick = $("#askCancel").onclick = null; resolve(v); };
      $("#askOk").onclick = () => done(defVal == null ? true : inp.value.trim());
      $("#askCancel").onclick = () => done(defVal == null ? false : null);
      d.showModal();
      if (defVal != null) inp.focus();
    });
  }

  function initProfiles() {
    const switchProfile = (name) => {
      state.store.active = name;
      state.profile = E.mergeProfile(state.store.profiles[name]);
      saveStore(); renderTemplate();
      // isi yang sudah ditempel tetap ada, diklasifikasi ulang dengan aturan jurnal baru
      Object.keys(state.pending).forEach((k) => { if (state.pending[k]) { if (sec(k)) reclassify(k); else state.pending[k] = null; } });
      renderSections(); renderLimits(); refreshScan().then(renderSections);
      if (state.wholeClip) splitWholeNow(state.wholeClip, true); // tempelan keseluruhan dipecah ulang dengan judul bagian jurnal baru
      toast("Template aktif: " + name.split(" (")[0]);
    };
    $("#profileSelect").addEventListener("change", (e) => switchProfile(e.target.value));
    $("#journalSelect").addEventListener("change", (e) => switchProfile(e.target.value));
    $("#profDup").addEventListener("click", () => {
      let n = state.store.active + " (salinan)", k = 2;
      while (state.store.profiles[n]) n = state.store.active + " (salinan " + k++ + ")";
      const p = E.clone(state.profile); p.name = n;
      state.store.profiles[n] = p; state.store.active = n; state.profile = p;
      saveStore(); renderTemplate(); toast("Profil diduplikat: " + n);
    });
    $("#profRename").addEventListener("click", async () => {
      const cur = state.store.active;
      const n = await ask("Nama profil baru:", cur);
      if (!n || n === cur) return;
      if (state.store.profiles[n]) { toast("Nama sudah dipakai.", "err"); return; }
      state.store.profiles[n] = state.profile; delete state.store.profiles[cur];
      state.profile.name = n; state.store.active = n; saveStore(); renderTemplate();
    });
    $("#profDelete").addEventListener("click", async () => {
      if (Object.keys(state.store.profiles).length < 2) { toast("Minimal harus ada satu profil."); return; }
      if (!(await ask("Hapus profil " + state.store.active + "?"))) return;
      delete state.store.profiles[state.store.active];
      state.store.active = Object.keys(state.store.profiles)[0];
      state.profile = E.mergeProfile(state.store.profiles[state.store.active]);
      saveStore(); renderTemplate(); renderSections();
    });
    $("#profReset").addEventListener("click", async () => {
      const pr = E.presetFor(state.profile.base);
      if (!(await ask("Kembalikan profil ini ke pengaturan bawaan " + pr.name.split(" (")[0] + "?"))) return;
      const keep = state.store.active;
      state.profile = E.clone(pr); state.profile.name = keep;
      saveStore(); renderTemplate(); renderSections(); renderLimits(); toast("Profil dikembalikan ke bawaan.");
    });
    const dlg = $("#jsonDialog");
    $("#profExport").addEventListener("click", () => {
      $("#jsonTitle").textContent = "Ekspor profil — salin & simpan teks ini";
      $("#jsonText").value = JSON.stringify(state.profile, null, 2);
      $("#jsonApply").classList.add("hidden");
      dlg.showModal();
    });
    $("#profImport").addEventListener("click", () => {
      $("#jsonTitle").textContent = "Impor profil — tempel JSON profil di bawah";
      $("#jsonText").value = "";
      $("#jsonApply").classList.remove("hidden");
      dlg.showModal();
    });
    $("#jsonCopy").addEventListener("click", () => { $("#jsonText").select(); try { document.execCommand("copy"); toast("Disalin."); } catch (e) { /* */ } });
    $("#jsonClose").addEventListener("click", () => dlg.close());
    $("#jsonApply").addEventListener("click", () => {
      try {
        const p = E.mergeProfile(JSON.parse($("#jsonText").value));
        let n = p.name || "Profil impor", k = 2;
        while (state.store.profiles[n]) n = (p.name || "Profil impor") + " " + k++;
        p.name = n;
        state.store.profiles[n] = p; state.store.active = n; state.profile = p;
        saveStore(); renderTemplate(); renderSections(); dlg.close(); toast("Profil diimpor: " + n, "ok");
      } catch (e) { toast("JSON tidak valid: " + e.message, "err"); }
    });
  }

  /* ---------------- tab Rumus ---------------- */
  const SYMBOLS = [
    ["α", "\\alpha "], ["β", "\\beta "], ["γ", "\\gamma "], ["δ", "\\delta "], ["ε", "\\varepsilon "], ["θ", "\\theta "], ["λ", "\\lambda "], ["μ", "\\mu "], ["σ", "\\sigma "], ["χ", "\\chi "], ["Σ", "\\Sigma "],
    ["x²", "^{2}"], ["xᵢ", "_{i}"], ["a⁄b", "\\frac{}{}"], ["√", "\\sqrt{}"], ["∑ⁿ", "\\sum_{i=1}^{n} "], ["x̄", "\\bar{}"], ["ŷ", "\\hat{}"],
    ["×", "\\times "], ["·", "\\cdot "], ["±", "\\pm "], ["≤", "\\leq "], ["≥", "\\geq "], ["≠", "\\neq "], ["≈", "\\approx "], ["∞", "\\infty "], ["( )", "\\left(  \\right)"],
  ];
  const mathState = { mode: "display", last: null };
  const TM = () => window.TplMath;

  function eqCurrent() {
    const raw = $("#eqInput").value;
    if (!raw.trim()) return null;
    if (mathState.grabbed && mathState.grabbed.src === raw) return mathState.grabbed.res;
    return TM().parse(raw);
  }
  function renderEqPreview() {
    const box = $("#eqPreview");
    const r = eqCurrent();
    if (!r) { box.innerHTML = '<span class="muted">Pratinjau rumus muncul di sini.</span>'; return; }
    if (r.error) { box.innerHTML = `<span class="err">${esc(r.error)}</span>`; return; }
    if (r.number && !$("#eqNumber").dataset.touched) $("#eqNumber").value = r.number;
    const num = mathState.mode === "display" && numberingChoice() !== "none" && $("#eqNumber").value.trim() ? `<span class="eqnum">(${esc($("#eqNumber").value.trim().replace(/^\((.*)\)$/, "$1"))})</span>` : "";
    box.innerHTML = `<div class="eq-render ${mathState.mode}"><math display="${mathState.mode === "display" ? "block" : "inline"}">${TM().toMathML(r.ast)}</math>${num}</div><div class="eq-tex" title="LaTeX">${esc(TM().toLatex(r.ast))}</div>`;
  }
  function numberingChoice() {
    const v = $("#eqNumbering").value;
    return v === "profile" ? ((state.profile.equation || {}).numbering || "tab") : v;
  }
  async function copyText(t, what) {
    try { await navigator.clipboard.writeText(t); toast(what + " disalin.", "ok"); return; } catch (e) { /* WebView Office: pakai cara lama */ }
    const ta = document.createElement("textarea");
    ta.value = t; ta.style.position = "fixed"; ta.style.opacity = "0"; document.body.appendChild(ta); ta.select();
    let ok = false; try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
    ta.remove();
    toast(ok ? what + " disalin." : "Tidak bisa menyalin otomatis — salin manual dari kotak rumus.", ok ? "ok" : "err");
  }
  function insertAtCaret(ta, snippet) {
    const a = ta.selectionStart, b = ta.selectionEnd, v = ta.value;
    const sel = v.slice(a, b);
    let ins = snippet, caret;
    const hole = snippet.indexOf("{}");
    if (hole >= 0) { ins = snippet.slice(0, hole + 1) + sel + snippet.slice(hole + 1); caret = a + hole + 1 + sel.length; }
    else if (snippet.includes("  ")) { const k = snippet.indexOf("  ") + 1; ins = snippet.slice(0, k) + sel + snippet.slice(k); caret = a + k + sel.length; }
    else caret = a + ins.length;
    ta.value = v.slice(0, a) + ins + v.slice(b);
    ta.focus(); ta.setSelectionRange(caret, caret);
    mathState.grabbed = null;
    renderEqPreview();
  }
  /** Tempel ke kotak rumus: ambil LaTeX dari HTML (Word/KaTeX/MathJax/Wikipedia) bila ada. */
  function onEqPaste(ev) {
    const cd = ev.clipboardData || window.clipboardData;
    const html = cd && cd.getData("text/html");
    if (!html || !/msEquation|<math|katex|mjx-container|mwe-math/i.test(html)) return; // teks biasa: biarkan
    const parsed = E.parseHtml(html);
    const m = parsed.blocks.map((b) => b.math).filter(Boolean)[0];
    if (!m || !m.ast) return;
    ev.preventDefault();
    const tex = m.tex || TM().toLatex(m.ast);
    $("#eqInput").value = tex + (m.number ? " \\tag{" + m.number + "}" : "");
    mathState.grabbed = m.omml ? { src: $("#eqInput").value, res: { ast: m.ast, tex, number: m.number, omml: m.omml } } : null;
    renderEqPreview();
    toast("Rumus dari " + (m.source === "word" ? "Word" : "web") + " terbaca.", "ok");
  }
  function eqForInsert() {
    const r = eqCurrent();
    if (!r) { toast("Tulis atau tempel rumus dulu.", "err"); return null; }
    if (r.error) { toast(r.error, "err"); return null; }
    const numbering = numberingChoice();
    const number = numbering === "none" ? null : ($("#eqNumber").value.trim() || null);
    return { eq: { ast: r.ast, omml: r.omml, number }, numbering };
  }
  async function eqInsert() {
    if (!needWord()) return;
    const x = eqForInsert(); if (!x) return;
    const prof = Object.assign(E.clone(state.profile), { equation: Object.assign({}, state.profile.equation, { numbering: x.numbering }) });
    setBusy(true);
    try {
      await WordOps.insertEquation(x.eq, prof, { mode: mathState.mode });
      toast(`✓ Rumus disisipkan${x.eq.number && mathState.mode === "display" ? " (" + x.eq.number + ")" : ""}.`, "ok");
      bumpNumber();
    } catch (e) { toast("Gagal menyisipkan rumus: " + errMsg(e), "err"); } finally { setBusy(false); }
  }
  function bumpNumber() {
    const inp = $("#eqNumber"), v = inp.value.trim();
    if (mathState.mode === "display" && /^\d+$/.test(v)) { inp.value = String(+v + 1); inp.dataset.touched = "1"; }
  }
  async function eqConvert() {
    if (!needWord()) return;
    const numbering = numberingChoice();
    const prof = Object.assign(E.clone(state.profile), { equation: Object.assign({}, state.profile.equation, { numbering }) });
    setBusy(true);
    try {
      const r = await WordOps.convertSelection(prof, { number: numbering === "none" ? null : $("#eqNumber").value.trim() });
      toast(r.mode === "inline" ? "✓ Teks terpilih diubah jadi rumus (dalam kalimat)." : `✓ Baris diubah jadi rumus${r.number ? " (" + r.number + ")" : ""}.`, "ok");
      if (r.mode === "display" && r.number) bumpNumber();
    } catch (e) { toast(errMsg(e), "err"); } finally { setBusy(false); }
  }
  async function eqGrab() {
    if (!needWord()) return;
    setBusy(true);
    try {
      const r = await WordOps.readSelectedEquation();
      if (!r) { toast("Tidak ada rumus di posisi kursor. Klik di dalam rumus Word lalu coba lagi.", "err"); return; }
      $("#eqInput").value = r.tex;
      if (r.number) { $("#eqNumber").value = r.number; $("#eqNumber").dataset.touched = "1"; }
      mathState.grabbed = null;
      renderEqPreview();
      toast(`✓ Rumus diambil${r.count > 1 ? ` (${r.count} rumus digabung)` : ""} — bisa disalin sebagai LaTeX/MathML atau diedit.`, "ok");
    } catch (e) { toast("Gagal membaca rumus: " + errMsg(e), "err"); } finally { setBusy(false); }
  }
  async function eqAutoNumber() {
    if (!needWord()) return;
    try { const n = await WordOps.nextEquationNumber(); $("#eqNumber").value = String(n); $("#eqNumber").dataset.touched = "1"; renderEqPreview(); toast("Nomor berikutnya: (" + n + ")"); }
    catch (e) { toast(errMsg(e), "err"); }
  }
  function renderLibrary() {
    const host = $("#eqLibrary");
    const groups = {};
    TM().LIBRARY.forEach((x, i) => (groups[x.group] = groups[x.group] || []).push([x, i]));
    host.innerHTML = Object.entries(groups).map(([g, xs]) => `<div class="libgroup"><div class="libtitle">${esc(g)}</div><div class="chips">${xs.map(([x, i]) => `<button type="button" class="chip" data-i="${i}" title="${esc(x.tex)}">${esc(x.name)}</button>`).join("")}</div></div>`).join("");
    host.querySelectorAll(".chip").forEach((b) => b.addEventListener("click", () => {
      $("#eqInput").value = TM().LIBRARY[+b.dataset.i].tex;
      mathState.grabbed = null;
      renderEqPreview();
      $("#eqInput").focus();
    }));
  }
  function initMath() {
    if (!TM()) return;
    const ta = $("#eqInput");
    let t;
    ta.addEventListener("input", () => { mathState.grabbed = null; clearTimeout(t); t = setTimeout(renderEqPreview, 150); });
    ta.addEventListener("paste", onEqPaste);
    $("#eqSymbols").innerHTML = SYMBOLS.map(([l, s], i) => `<button type="button" class="sym" data-i="${i}" title="${esc(s.trim())}">${esc(l)}</button>`).join("");
    $("#eqSymbols").querySelectorAll(".sym").forEach((b) => b.addEventListener("click", () => insertAtCaret(ta, SYMBOLS[+b.dataset.i][1])));
    document.querySelectorAll("#eqModeSeg button").forEach((b) => b.addEventListener("click", () => {
      mathState.mode = b.dataset.mode;
      document.querySelectorAll("#eqModeSeg button").forEach((x) => x.classList.toggle("on", x === b));
      $("#eqNumRow").classList.toggle("hidden", mathState.mode === "inline");
      renderEqPreview();
    }));
    $("#eqNumbering").addEventListener("change", renderEqPreview);
    $("#eqNumber").addEventListener("input", () => { $("#eqNumber").dataset.touched = $("#eqNumber").value ? "1" : ""; renderEqPreview(); });
    $("#eqInsert").addEventListener("click", eqInsert);
    $("#eqConvert").addEventListener("click", eqConvert);
    $("#eqGrab").addEventListener("click", eqGrab);
    $("#eqAutoNum").addEventListener("click", eqAutoNumber);
    const need = (f) => () => { const r = eqCurrent(); if (!r || r.error) { toast("Belum ada rumus yang valid.", "err"); return; } f(r); };
    $("#eqCopyTex").addEventListener("click", need((r) => copyText(TM().toLatex(r.ast), "LaTeX")));
    $("#eqCopyMml").addEventListener("click", need((r) => copyText(`<math xmlns="http://www.w3.org/1998/Math/MathML" display="block">${TM().toMathML(r.ast)}</math>`, "MathML")));
    $("#eqCopyUni").addEventListener("click", need((r) => copyText(TM().toUnicode(r.ast).trim(), "Teks rumus")));
    renderLibrary();
  }

  /* ---------------- templating: naskah (dokumen terbuka / file) -> periksa -> dokumen baru berformat template ---------------- */
  const GEN_VER = "13.3";
  const gen = { file: null, useOpen: true, a: null, form: null, result: null, busy: false, checkedOnce: false };
  const TM2 = () => window.TplMeta;
  const absText = (paras) => (paras || []).map((p) => p.map((r) => r.text).join("")).join("\n\n");
  function genBases() {
    const D = window.TplDocgen;
    const sk = (D && D.SKELETONS) || {};
    const seen = new Set(), list = [];
    E.PRESETS.forEach((pr) => { if (!seen.has(pr.base)) { seen.add(pr.base); list.push({ base: pr.base, name: pr.name, ready: !!sk[pr.base] }); } });
    Object.values(customJournals()).forEach((cj) => list.push({ base: "custom:" + cj.id, name: `${cj.abbrev} — ${cj.journalName} (tambahan)`, ready: true }));
    list.sort((a, b) => b.ready - a.ready);
    return list;
  }
  function genProfile(base) {
    const act = state.store.profiles[state.store.active];
    if (act && act.base === base && !act.custom) return E.clone(act);
    const own = Object.values(state.store.profiles).find((p) => p.base === base && !p.custom);
    return E.clone(own || E.presetFor(base));
  }

  /* --- jurnal tambahan (dibuat dari file contoh): data di state.store.customJournals, kerangka .docx di IndexedDB --- */
  const customJournals = () => (state.store.customJournals = state.store.customJournals || {});
  const SKDB = {
    db: null,
    open() {
      if (this.db) return Promise.resolve(this.db);
      return new Promise((res, rej) => {
        try {
          const rq = indexedDB.open("template-paste", 1);
          rq.onupgradeneeded = () => rq.result.createObjectStore("skeletons");
          rq.onsuccess = () => { this.db = rq.result; res(this.db); };
          rq.onerror = () => rej(rq.error);
        } catch (e) { rej(e); }
      });
    },
    async op(mode, fn) {
      const db = await this.open();
      return new Promise((res, rej) => { const tx = db.transaction("skeletons", mode); const rq = fn(tx.objectStore("skeletons")); tx.oncomplete = () => res(rq && rq.result); tx.onerror = () => rej(tx.error); });
    },
    async put(id, bytes) {
      try { await this.op("readwrite", (st) => st.put(bytes, id)); return; }
      catch (e) { localStorage.setItem("tpl-skel-" + id, await new window.JSZip().file("x", bytes).file("x").async("base64")); } // cadangan
    },
    async get(id) {
      try { const v = await this.op("readonly", (st) => st.get(id)); if (v) return v; } catch (e) { /* cadangan */ }
      const b = localStorage.getItem("tpl-skel-" + id);
      if (!b) return null;
      const bin = atob(b), out = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
      return out;
    },
    async del(id) {
      try { await this.op("readwrite", (st) => st.delete(id)); } catch (e) { /* */ }
      try { localStorage.removeItem("tpl-skel-" + id); } catch (e) { /* */ }
    },
  };
  /** pilihan template → { value, layout, profile, journalInfo, label, skeleton() } */
  function genTarget(value) {
    value = value || $("#genJournal").value;
    const S = window.TplSkeleton, D = window.TplDocgen;
    if (/^custom:/.test(value)) {
      const cj = customJournals()[value.slice(7)];
      if (!cj) throw new Error("Jurnal tambahan tidak ditemukan; pilih ulang template.");
      const prof = E.clone(state.store.profiles[cj.profileName] || S.makeProfile(E.presetFor(cj.layout), cj, cj.abbrev));
      prof.custom = prof.custom || { id: cj.id, layout: cj.layout, doiPrefix: cj.doiPrefix, dateFormat: cj.dateFormat, citeVolumeItalic: cj.citeVolumeItalic };
      return { value, layout: cj.layout, profile: prof, journalInfo: S.journalInfoOf(prof), label: cj.abbrev, custom: cj,
        skeleton: async () => { const b = await SKDB.get(cj.id); if (!b) throw new Error("kerangka jurnal tambahan tidak ditemukan di penyimpanan add-in; tambahkan ulang dari file contoh"); return b; } };
    }
    return { value, layout: value, profile: genProfile(value), journalInfo: {}, label: ((E.presetFor(value) || {}).journal || {}).abbrev || value.toUpperCase(),
      skeleton: async () => { const r = await fetch(D.SKELETONS[value] + "?v=" + GEN_VER); if (!r.ok) throw new Error(`kerangka template tidak bisa dimuat (HTTP ${r.status})`); return r.arrayBuffer(); } };
  }
  function genSrcName() {
    if (!gen.useOpen && gen.file) return gen.file.name;
    try { const u = Office.context.document.url; if (u) return decodeURIComponent(u.split(/[\\/]/).pop()); } catch (e) { /* */ }
    return "naskah.docx";
  }
  function genOutName() { let lb = "TEMPLATE"; try { lb = genTarget().label; } catch (e) { /* */ } return `${genSrcName().replace(/\.docx?$/i, "")}_${lb.replace(/[^\w-]+/g, "")}.docx`; }
  function genRenderSrc() {
    const open = gen.useOpen && state.inWord;
    $("#genSrcName").textContent = open ? "dokumen yang sedang terbuka" : gen.file ? gen.file.name : "belum dipilih";
    $("#genPick").textContent = open ? "pakai file .docx lain…" : gen.file ? "ganti file…" : "pilih file .docx…";
    $("#genUseOpen").classList.toggle("hidden", !(state.inWord && !gen.useOpen));
  }
  /** isi dokumen yang sedang terbuka sebagai .docx (Office File API), cadangan: OOXML isi dokumen */
  function readOpenDocx() {
    return new Promise((resolve, reject) => {
      if (!(window.Office && Office.context && Office.context.document && Office.context.document.getFileAsync)) return reject(new Error("File API tidak tersedia"));
      Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(r.error || new Error("gagal membaca dokumen"));
        const f = r.value, n = f.sliceCount, parts = [];
        let got = 0;
        const next = (i) => f.getSliceAsync(i, (sr) => {
          if (sr.status !== Office.AsyncResultStatus.Succeeded) { f.closeAsync(); return reject(sr.error || new Error("gagal membaca dokumen")); }
          parts[i] = sr.value.data; got++;
          if (got === n) {
            f.closeAsync();
            const total = parts.reduce((a, p) => a + p.length, 0), out = new Uint8Array(total);
            let o = 0; parts.forEach((p) => { out.set(p, o); o += p.length; });
            resolve(out);
          } else next(i + 1);
        });
        next(0);
      });
    });
  }
  async function genSource() {
    const D = window.TplDocgen;
    if (!(gen.useOpen && state.inWord)) {
      if (!gen.file) throw new Error("pilih file naskah .docx dulu");
      return gen.file.arrayBuffer();
    }
    try { return await readOpenDocx(); }
    catch (e) {
      const flat = await Word.run(async (ctx) => { const x = ctx.document.body.getOoxml(); await ctx.sync(); return x.value; });
      return D.fromFlatOpc(flat, window.JSZip);
    }
  }

  /* --- formulir hasil cek --- */
  function genFormFrom(meta) {
    return {
      title: meta.title || "",
      authors: (meta.authors || []).map((a) => ({ name: a.name, aff: (a.aff || []).join(","), corresponding: !!a.corresponding })),
      affiliations: (meta.affiliations || []).slice(),
      email: meta.email || "",
      keywords: (meta.keywords || []).join("; "),
      abstract: absText(meta.abstract),
      history: Object.assign({ received: "", revised: "", accepted: "" }, meta.history || {}),
      editorial: { volume: "", number: "", year: "", pages: "", doi: "" },
      sections: {},
    };
  }
  /** status isian: naskah (terdeteksi, belum diubah) | manual (diubah/diisi) | contoh (kosong) */
  function genStatus(key) {
    const f = gen.form, d = genFormFrom(gen.a.meta);
    const norm = (v) => JSON.stringify(v);
    const val = { title: f.title.trim(), people: norm([f.authors.filter((a) => a.name.trim()), f.affiliations.filter((x) => x.trim())]), email: f.email.trim(), keywords: f.keywords.trim(), abstract: f.abstract.trim() }[key];
    const det = { title: d.title.trim(), people: norm([d.authors, d.affiliations]), email: d.email.trim(), keywords: d.keywords.trim(), abstract: d.abstract.trim() }[key];
    const empty = key === "people" ? !f.authors.some((a) => a.name.trim()) : !val;
    if (empty) return "contoh";
    return val === det ? "naskah" : "manual";
  }
  const CHIP = { naskah: ["ok", "terdeteksi"], manual: ["man", "diisi manual"], contoh: ["miss", "tidak ada"] };
  const chip = (st) => `<span class="gchip ${CHIP[st][0]}">${CHIP[st][1]}</span>`;
  function genRenderCheck() {
    const host = $("#genCheckOut");
    if (!gen.a) { host.innerHTML = ""; $("#genGoRow").classList.add("hidden"); return; }
    const f = gen.form, TMm = TM2();
    const absWords = TMm ? TMm.words(f.abstract) : 0;
    const authorsRows = f.authors.map((a, i) => `
      <div class="arow" data-i="${i}">
        <input class="a-name" type="text" value="${esc(a.name)}" placeholder="Nama penulis" aria-label="Nama penulis ${i + 1}">
        <input class="a-aff" type="text" value="${esc(a.aff)}" placeholder="1" title="Nomor afiliasi (mis. 1 atau 1,2)" aria-label="Nomor afiliasi">
        <label class="a-cor" title="Penulis korespondensi"><input type="radio" name="gcorr" ${a.corresponding ? "checked" : ""}>*</label>
        <button type="button" class="xbtn a-del" title="Hapus penulis">×</button>
      </div>`).join("");
    const affRows = f.affiliations.map((t, i) => `
      <div class="frow" data-i="${i}"><span class="fnum">${i + 1}</span><input class="f-text" type="text" value="${esc(t)}" placeholder="Departemen, Institusi, Kota, Negara" aria-label="Afiliasi ${i + 1}"><button type="button" class="xbtn f-del" title="Hapus afiliasi">×</button></div>`).join("");
    const secRows = gen.a.sections.map((sx) => {
      const manual = (f.sections[sx.key] || "").trim();
      const st = sx.found ? "naskah" : manual ? "manual" : "contoh";
      const lbl = sx.found ? `<span class="gchip ok">${fmtN(sx.blocks)} paragraf</span>` : chip(st);
      return `<div class="gitem sec-item ${sx.found ? "" : "open"}" data-key="${esc(sx.key)}">
        <div class="ghead"><span class="gname">${esc(sx.title)}</span>${lbl}</div>
        ${sx.found ? "" : `<textarea class="s-text" rows="3" placeholder="Bagian ini tidak ada di naskah. Tempel/ketik isinya di sini, atau kosongkan untuk memakai teks contoh.">${esc(f.sections[sx.key] || "")}</textarea>`}
      </div>`;
    }).join("");
    let lay = $("#genJournal").value; try { lay = genTarget().layout; } catch (e) { /* */ }
    const jinfo = ((window.TplDocgen && window.TplDocgen.JOURNAL_INFO) || {})[lay] || {};
    const cite = (jinfo.front || "jepsi") === "jepsi";
    const extras = gen.a.extras.length ? `<p class="hint">Bagian tambahan dari naskah (diletakkan sebelum REFERENCES): ${gen.a.extras.map((x) => esc(x.title)).join(", ")}.</p>` : "";
    const nMissing = ["title", "people", "email", "abstract", "keywords"].filter((k) => genStatus(k) === "contoh").length + gen.a.sections.filter((x) => !x.found && !(f.sections[x.key] || "").trim()).length;
    host.innerHTML = `
      <div class="gsum ${nMissing ? "warn" : "ok"}">${nMissing ? `${nMissing} isian tidak ada di naskah — isi manual di bawah, atau biarkan kosong untuk memakai data contoh.` : "Semua isian template ditemukan di naskah."}</div>
      <div class="ggroup">Halaman depan</div>
      <div class="gitem" data-k="title"><div class="ghead"><span class="gname">Judul artikel</span>${chip(genStatus("title"))}</div>
        <textarea id="gTitle" rows="3" placeholder="Judul artikel">${esc(f.title)}</textarea></div>
      <div class="gitem" data-k="people"><div class="ghead"><span class="gname">Penulis &amp; afiliasi</span>${chip(genStatus("people"))}</div>
        <div class="sublbl">Penulis <span class="muted">(nama · no. afiliasi · * korespondensi)</span></div>
        <div id="gAuthors">${authorsRows || '<p class="hint m0">Belum ada penulis.</p>'}</div>
        <button type="button" class="linkbtn" id="gAddAuthor">+ Tambah penulis</button>
        <div class="sublbl">Afiliasi / instansi</div>
        <div id="gAffs">${affRows || '<p class="hint m0">Belum ada afiliasi.</p>'}</div>
        <button type="button" class="linkbtn" id="gAddAff">+ Tambah afiliasi</button>
        <details class="gpaste" ${f.authors.length ? "" : "open"}><summary>Tempel daftar penulis &amp; instansi (dipisah otomatis)</summary>
          <textarea id="gPeople" rows="4" placeholder="Satu baris per penulis atau instansi, mis.&#10;Ahmad Fauzi¹, Siti Rahma²*&#10;¹Universitas Negeri Makassar, Makassar, Indonesia&#10;²Kyoto University, Japan&#10;siti.rahma@email.com"></textarea>
          <button type="button" class="btn small" id="gParse">Pisahkan nama &amp; instansi</button>
        </details></div>
      <div class="gitem" data-k="email"><div class="ghead"><span class="gname">E-mail korespondensi</span>${chip(genStatus("email"))}</div>
        <input id="gEmail" type="email" value="${esc(f.email)}" placeholder="nama@institusi.ac.id"></div>
      <div class="gitem" data-k="abstract"><div class="ghead"><span class="gname">Abstrak <span class="muted">${absWords ? fmtN(absWords) + " kata" : ""}</span></span>${chip(genStatus("abstract"))}</div>
        <textarea id="gAbstract" rows="${f.abstract ? 5 : 3}" placeholder="Tempel abstrak di sini">${esc(f.abstract)}</textarea></div>
      <div class="gitem" data-k="keywords"><div class="ghead"><span class="gname">Keywords</span>${chip(genStatus("keywords"))}</div>
        <input id="gKeywords" type="text" value="${esc(f.keywords)}" placeholder="Kata kunci 1; Kata kunci 2; …"></div>
      <div class="ggroup">Isi artikel</div>
      ${secRows}
      ${extras}
      <details class="gitem gedit"><summary class="ghead"><span class="gname">Data redaksi <span class="muted">(tidak dicek)</span></span><span class="gchip">${f.history.received || f.history.accepted ? "sebagian dari naskah" : "data contoh"}</span></summary>
        ${cite
          ? '<p class="hint m0">Riwayat artikel, volume/nomor, halaman, dan DOI diisi redaksi. Kosong = data contoh. <i>To cite this article</i> disusun otomatis dari penulis dan judul.</p>'
          : '<p class="hint m0">Tanggal Received/Revised/Accepted diisi redaksi (ditulis dd.mm.yyyy). Kosong = data contoh.</p>'}
        <div class="egrid">
          <label>Received<input data-h="received" type="text" value="${esc(f.history.received)}" placeholder="${cite ? "January 14, 2026" : "14.01.2026"}"></label>
          <label>Revised<input data-h="revised" type="text" value="${esc(f.history.revised)}" placeholder="${cite ? "March 2, 2026" : "02.03.2026"}"></label>
          <label>Accepted<input data-h="accepted" type="text" value="${esc(f.history.accepted)}" placeholder="${cite ? "April 18, 2026" : "18.04.2026"}"></label>
          ${cite ? `<label>Volume<input data-e="volume" type="text" value="${esc(f.editorial.volume)}" placeholder="dari header"></label>
          <label>Nomor<input data-e="number" type="text" value="${esc(f.editorial.number)}" placeholder="dari header"></label>
          <label>Tahun<input data-e="year" type="text" value="${esc(f.editorial.year)}" placeholder="dari header"></label>
          <label>Halaman<input data-e="pages" type="text" value="${esc(f.editorial.pages)}" placeholder="1–15"></label>
          <label class="wide">DOI<input data-e="doi" type="text" value="${esc(f.editorial.doi)}" placeholder="https://doi.org/…"></label>` : ""}
        </div>
      </details>
      <details class="gitem"><summary class="ghead"><span class="gname">Pemetaan judul naskah</span></summary>${gen.a.log.map((l) => `<p class="glog">${esc(l)}</p>`).join("")}</details>`;
    $("#genGoRow").classList.remove("hidden");
    genBindCheck();
  }
  function genRefreshChips() {
    // perbarui label status tanpa merender ulang input yang sedang diketik
    ["title", "people", "email", "abstract", "keywords"].forEach((k) => {
      const el = $(`.gitem[data-k="${k}"] .gchip`);
      if (el) { const st = genStatus(k); el.className = "gchip " + CHIP[st][0]; el.textContent = CHIP[st][1]; }
    });
    const aw = $('.gitem[data-k="abstract"] .gname .muted');
    if (aw && TM2()) { const n = TM2().words(gen.form.abstract); aw.textContent = n ? fmtN(n) + " kata" : ""; }
  }
  function genBindCheck() {
    const f = gen.form;
    const on = (sel, ev, fn) => { const el = $(sel); if (el) el.addEventListener(ev, fn); };
    on("#gTitle", "input", (e) => { f.title = e.target.value; genRefreshChips(); });
    on("#gEmail", "input", (e) => { f.email = e.target.value; genRefreshChips(); });
    on("#gAbstract", "input", (e) => { f.abstract = e.target.value; genRefreshChips(); });
    on("#gKeywords", "input", (e) => { f.keywords = e.target.value; genRefreshChips(); });
    document.querySelectorAll("#gAuthors .arow").forEach((row) => {
      const a = f.authors[+row.dataset.i];
      row.querySelector(".a-name").addEventListener("input", (e) => { a.name = e.target.value; genRefreshChips(); });
      row.querySelector(".a-aff").addEventListener("input", (e) => { a.aff = e.target.value; genRefreshChips(); });
      row.querySelector(".a-cor input").addEventListener("change", () => { f.authors.forEach((x) => (x.corresponding = x === a)); genRefreshChips(); });
      row.querySelector(".a-del").addEventListener("click", () => { f.authors.splice(+row.dataset.i, 1); genRenderCheck(); });
    });
    document.querySelectorAll("#gAffs .frow").forEach((row) => {
      const i = +row.dataset.i;
      row.querySelector(".f-text").addEventListener("input", (e) => { f.affiliations[i] = e.target.value; genRefreshChips(); });
      row.querySelector(".f-del").addEventListener("click", () => {
        f.affiliations.splice(i, 1);
        // nomor afiliasi penulis ikut bergeser
        f.authors.forEach((a) => { a.aff = String(a.aff).split(/[,\s]+/).filter(Boolean).map(Number).filter((n) => n !== i + 1).map((n) => (n > i + 1 ? n - 1 : n)).join(","); });
        genRenderCheck();
      });
    });
    on("#gAddAuthor", "click", () => { f.authors.push({ name: "", aff: f.affiliations.length ? "1" : "", corresponding: !f.authors.length }); genRenderCheck(); const last = document.querySelectorAll("#gAuthors .a-name"); if (last.length) last[last.length - 1].focus(); });
    on("#gAddAff", "click", () => { f.affiliations.push(""); genRenderCheck(); const last = document.querySelectorAll("#gAffs .f-text"); if (last.length) last[last.length - 1].focus(); });
    on("#gParse", "click", () => {
      const txt = $("#gPeople").value;
      if (!txt.trim()) { toast("Tempel dulu baris penulis dan instansinya.", "err"); return; }
      const r = TM2().parsePeopleText(txt);
      if (!r.authors.length && !r.affiliations.length) { toast("Tidak ada nama atau instansi yang dikenali.", "err"); return; }
      f.authors = r.authors.map((a) => ({ name: a.name, aff: a.aff.join(","), corresponding: a.corresponding }));
      f.affiliations = r.affiliations;
      if (r.email && !f.email.trim()) f.email = r.email;
      genRenderCheck();
      toast(`${r.authors.length} penulis dan ${r.affiliations.length} instansi dikenali.`, "ok");
    });
    document.querySelectorAll(".sec-item .s-text").forEach((ta) => ta.addEventListener("input", (e) => {
      const key = ta.closest(".sec-item").dataset.key;
      f.sections[key] = e.target.value;
      const sx = gen.a.sections.find((x) => x.key === key);
      const el = ta.closest(".sec-item").querySelector(".gchip");
      const st = e.target.value.trim() ? "manual" : "contoh";
      if (el && sx && !sx.found) { el.className = "gchip " + CHIP[st][0]; el.textContent = CHIP[st][1]; }
    }));
    document.querySelectorAll(".egrid input[data-h]").forEach((i) => i.addEventListener("input", (e) => { f.history[i.dataset.h] = e.target.value; }));
    document.querySelectorAll(".egrid input[data-e]").forEach((i) => i.addEventListener("input", (e) => { f.editorial[i.dataset.e] = e.target.value; }));
  }
  /** formulir → meta untuk TplDocgen */
  function genMetaFromForm() {
    const f = gen.form, M = TM2();
    const st = (k) => genStatus(k);
    const src = {};
    ["title", "email", "abstract", "keywords"].forEach((k) => { if (st(k) === "manual") src[k] = "manual"; });
    if (st("people") === "manual") { src.authors = "manual"; src.affiliations = "manual"; }
    const absSame = f.abstract.trim() === absText(gen.a.meta.abstract).trim();
    return {
      title: f.title.trim(),
      authors: f.authors.filter((a) => a.name.trim()).map((a) => ({ name: a.name.trim(), aff: String(a.aff).split(/[,\s;]+/).map(Number).filter((n) => n > 0), corresponding: a.corresponding })),
      affiliations: f.affiliations.map((x) => x.trim()).filter(Boolean),
      email: f.email.trim(),
      keywords: M ? M.splitKeywords(f.keywords) : f.keywords.split(/;/).map((x) => x.trim()).filter(Boolean),
      abstract: absSame ? gen.a.meta.abstract : f.abstract.split(/\n\s*\n|\n/).map((t) => t.trim()).filter(Boolean).map((t) => [{ text: t }]),
      history: { received: M ? M.normDate(f.history.received) : f.history.received, revised: M ? M.normDate(f.history.revised) : f.history.revised, accepted: M ? M.normDate(f.history.accepted) : f.history.accepted },
      editorial: f.editorial,
      src,
    };
  }

  async function genCheck() {
    const D = window.TplDocgen;
    if (gen.busy) return;
    if (!D || !window.JSZip || !TM2()) { toast("Modul templating belum termuat — muat ulang add-in.", "err"); return; }
    if (!(gen.useOpen && state.inWord) && !gen.file) { toast("Buka naskah di Word, atau pilih file .docx.", "err"); return; }
    gen.busy = true; setBusy(true);
    const btn = $("#genCheck"); btn.textContent = "Memeriksa…";
    $("#genResult").innerHTML = "";
    $("#genCheckOut").innerHTML = '<p class="hint">Membaca naskah…</p>';
    try {
      const source = await genSource();
      gen.a = await D.analyze({ source, profile: genTarget().profile, JSZip: window.JSZip });
      gen.form = genFormFrom(gen.a.meta);
      gen.result = null;
      genRenderCheck();
    } catch (e) {
      gen.a = null;
      $("#genCheckOut").innerHTML = `<p class="warnline">Gagal membaca naskah: ${esc(errMsg(e))}</p>`;
      $("#genGoRow").classList.add("hidden");
    } finally {
      gen.busy = false; setBusy(false); btn.textContent = "Periksa ulang";
    }
  }

  function genReport(r) {
    const rp = r.report;
    const stat = (n, l) => `<div class="gs"><b>${fmtN(n)}</b><span>${l}</span></div>`;
    const NAMES = { title: "judul", authors: "penulis", affiliations: "afiliasi", email: "e-mail", abstract: "abstrak", keywords: "keywords" };
    const sample = Object.keys(NAMES).filter((k) => rp.front[k] === "contoh").map((k) => NAMES[k]).concat(rp.missing);
    const canOpen = state.inWord;
    return `<div class="gen-ok">✓ Dokumen ${esc(r.journal)} dibuat</div>
      <div class="gstats">${stat(rp.outline.length, "bagian")}${stat(rp.headings, "sub-heading")}${stat(rp.paragraphs, "paragraf")}${stat(rp.tables, "tabel")}${rp.figures ? stat(rp.figures, "gambar") : ""}${rp.equations ? stat(rp.equations, "rumus") : ""}${stat(rp.references, "referensi")}</div>
      <div class="btnrow">
        ${canOpen ? '<button class="btn primary" id="genOpen">Buka di Word</button>' : ""}
        <button class="btn${canOpen ? "" : " primary"}" id="genSave">Unduh .docx</button>
      </div>
      <p class="hint">${sample.length ? `Masih memakai <b>data contoh</b>: ${esc(sample.join(", "))}` : "Semua isian halaman depan dari naskah/isian manual"}; data redaksi (${r.cite ? "riwayat artikel, volume/nomor, halaman, DOI" : "tanggal Received/Revised/Accepted"})${rp.front.history === "naskah" ? " sebagian dari naskah" : " berupa data contoh"}. Periksa juga sub-heading dan tabel sebelum dikirim.</p>
      ${rp.citations ? `<details class="gitem"><summary class="ghead"><span class="gname">Bookmark &amp; tautan sitasi</span><span class="gchip ${rp.citations.uncited.length || rp.citations.unmatched.length ? "miss" : "ok"}">${fmtN(rp.citations.links)} tautan</span></summary>
        <p class="hint m0">Sitasi di teks dan sebutan Tabel/Gambar ditautkan (biru) ke bookmark entri daftar pustaka dan judul tabel/gambar, seperti naskah copyedit. ${fmtN(rp.citations.cited)} dari ${fmtN(rp.citations.references)} referensi dikutip di teks.</p>
        ${rp.citations.uncited.length ? `<p class="glog"><b>Tidak ditemukan di teks:</b> ${esc(rp.citations.uncited.join("; "))}</p>` : ""}
        ${rp.citations.unmatched.length ? `<p class="glog"><b>Sitasi tanpa pasangan di daftar pustaka:</b> ${esc(rp.citations.unmatched.join("; "))}</p>` : ""}
      </details>` : ""}`;
  }
  async function genOpen() {
    if (!gen.result || !needWord()) return;
    try {
      await Word.run(async (ctx) => { ctx.application.createDocument(gen.result.base64).open(); await ctx.sync(); });
      toast("Dokumen baru dibuka di Word.", "ok");
    } catch (e) { toast("Word tidak bisa membuka dokumen baru (" + errMsg(e) + "). Gunakan Unduh .docx.", "err", 7000); }
  }
  function genSave() {
    if (!gen.result) return;
    try {
      const a = document.createElement("a");
      a.href = URL.createObjectURL(gen.result.blob);
      a.download = genOutName();
      document.body.appendChild(a); a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
    } catch (e) { toast("Gagal mengunduh: " + errMsg(e), "err"); }
  }
  async function genRun() {
    const D = window.TplDocgen;
    if (!gen.a || gen.busy) return;
    let T;
    try { T = genTarget(); } catch (e) { toast(errMsg(e), "err"); return; }
    if (!T.custom && !D.SKELETONS[T.layout]) { toast("Template ini belum tersedia untuk Templating.", "err"); return; }
    gen.busy = true; setBusy(true);
    const btn = $("#genRun"); btn.textContent = "Membuat…";
    try {
      const sk = await T.skeleton();
      const r = await D.generate({ analysis: gen.a.analysis, skeleton: sk, profile: T.profile, base: T.layout, journalInfo: T.journalInfo, JSZip: window.JSZip, meta: genMetaFromForm(), manualSections: gen.form.sections });
      const opt = { compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" };
      const [base64, blob] = await Promise.all([r.zip.generateAsync(Object.assign({ type: "base64" }, opt)), r.zip.generateAsync(Object.assign({ type: "blob" }, opt))]);
      gen.result = { base64, blob, report: r.report, cite: ((D.JOURNAL_INFO[T.layout] || {}).front || "jepsi") === "jepsi", journal: T.label };
      $("#genResult").innerHTML = genReport(gen.result);
      const o = $("#genOpen"); if (o) o.addEventListener("click", genOpen);
      $("#genSave").addEventListener("click", genSave);
      if (state.inWord) await genOpen();
      else toast("Dokumen siap — klik Unduh .docx.", "ok");
      $("#genResult").scrollIntoView && $("#genResult").scrollIntoView({ behavior: "smooth", block: "nearest" });
    } catch (e) {
      $("#genResult").innerHTML = `<p class="warnline">Gagal membuat dokumen: ${esc(errMsg(e))}</p>`;
      toast("Gagal membuat dokumen: " + errMsg(e), "err", 7000);
    } finally { gen.busy = false; setBusy(false); btn.textContent = "Buat dokumen Word"; }
  }
  /* --- tambah jurnal dari file contoh --- */
  const aj = { file: null, useOpen: false, built: null };
  function ajRenderSrc() {
    const open = aj.useOpen && state.inWord;
    $("#ajSrcName").textContent = open ? "dokumen yang sedang terbuka" : aj.file ? aj.file.name : "belum dipilih";
    $("#ajPick").textContent = aj.file ? "ganti file…" : "pilih file .docx…";
    $("#ajUseOpen").classList.toggle("hidden", !state.inWord || open);
  }
  async function ajRead() {
    const S = window.TplSkeleton;
    if (!S) { toast("Modul templating belum termuat — muat ulang add-in.", "err"); return; }
    if (!(aj.useOpen && state.inWord) && !aj.file) { toast("Pilih file naskah copyedit jurnal tersebut (.docx).", "err"); return; }
    const out = $("#ajOut");
    out.innerHTML = '<p class="hint">Membaca file contoh…</p>';
    try {
      const bytes = aj.useOpen && state.inWord ? await readOpenDocx() : await aj.file.arrayBuffer();
      const zip = await window.JSZip.loadAsync(bytes);
      const guess = await S.guessLayout(zip, window.JSZip);
      if (guess && guess !== $("#ajLayout").value) { $("#ajLayout").value = guess; toast(`Tata letak contoh terdeteksi: seperti ${guess.toUpperCase()}.`, "ok"); }
      if (!guess) toast("Pola halaman depan contoh tidak dikenali; pastikan file ini naskah copyedit final jurnal tersebut.", "err", 6000);
      const r = await S.build({ sample: zip, layout: $("#ajLayout").value, JSZip: window.JSZip });
      const skBytes = await r.zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
      aj.built = { info: r.info, bytes: skBytes };
      const i = r.info;
      out.innerHTML = `
        <div class="gitem">
          <label class="ajrow">Nama jurnal<input type="text" id="ajName" value="${esc(i.journalName)}" placeholder="Nama lengkap jurnal (untuk To cite)"></label>
          <label class="ajrow">Singkatan<input type="text" id="ajAbbrev" value="${esc(i.abbrev)}" placeholder="mis. STDS"></label>
          ${i.layout === "jepsi" ? `<label class="ajrow">Awalan DOI<input type="text" id="ajDoi" value="${esc(i.doiPrefix)}" placeholder="10.xxxxx/singkatan"></label>` : ""}
          <div class="sublbl">Judul bagian dari contoh</div>
          <div class="ajchips">${i.sections.map((x) => `<span class="gchip ${x.key ? "ok" : ""}" title="${x.key ? "dikenali" : "bagian tambahan"}">${esc(x.title)}</span>`).join("")}</div>
          <p class="hint m0">Ukuran kerangka ${fmtN(Math.round(skBytes.length / 1024))} KB${i.issue ? ` · header: ${esc(i.issue)}` : ""}${i.dateFormat ? ` · format tanggal: ${esc(i.dateFormat)}` : ""}. Data penulis & isi artikel contoh tidak ikut disimpan.</p>
          ${i.warnings.length ? `<p class="warnline">${i.warnings.map(esc).join("<br>")}</p>` : ""}
          <div class="btnrow"><button class="btn primary small" id="ajSave">Simpan jurnal</button></div>
        </div>`;
      $("#ajSave").addEventListener("click", ajSave);
    } catch (e) {
      aj.built = null;
      out.innerHTML = `<p class="warnline">Gagal membaca contoh: ${esc(errMsg(e))}</p>`;
    }
  }
  async function ajSave() {
    const S = window.TplSkeleton;
    if (!aj.built) return;
    const info = Object.assign({}, aj.built.info);
    info.journalName = ($("#ajName").value || "").trim() || info.journalName;
    info.abbrev = (($("#ajAbbrev").value || "").trim() || info.abbrev || "JURNAL").toUpperCase().replace(/\s+/g, "");
    if ($("#ajDoi")) info.doiPrefix = ($("#ajDoi").value || "").trim().replace(/^https?:\/\/doi\.org\//i, "");
    if (!info.journalName) { toast("Isi nama jurnal dulu.", "err"); return; }
    info.id = info.abbrev.toLowerCase().replace(/[^a-z0-9]/g, "") + "-" + Date.now().toString(36);
    let pname = info.abbrev, k = 2;
    while (state.store.profiles[pname]) pname = info.abbrev + " " + k++;
    try {
      await SKDB.put(info.id, aj.built.bytes);
      const prof = S.makeProfile(E.presetFor(info.layout), info, pname);
      state.store.profiles[pname] = prof;
      customJournals()[info.id] = { id: info.id, journalName: info.journalName, abbrev: info.abbrev, layout: info.layout, doiPrefix: info.doiPrefix,
        dateFormat: info.dateFormat || "", citeVolumeItalic: !!info.citeVolumeItalic, sections: info.sections, issue: info.issue, profileName: pname, created: new Date().toISOString().slice(0, 10) };
      saveStore();
      renderTemplate();
      initGenJournals("custom:" + info.id);
      aj.built = null; $("#ajOut").innerHTML = ""; $("#ajBox").open = false;
      toast(`Jurnal ${info.abbrev} ditambahkan ke Templating (profil "${pname}" juga tersedia untuk Tempel & Rapikan).`, "ok", 6000);
      if (gen.a) genCheck();
    } catch (e) { toast("Gagal menyimpan jurnal: " + errMsg(e), "err", 7000); }
  }
  function renderCustomList() {
    const host = $("#genCustomList");
    const list = Object.values(customJournals());
    if (!list.length) { host.innerHTML = ""; return; }
    host.innerHTML = `<details class="gitem gcust"><summary class="ghead"><span class="gname">Jurnal tambahan</span><span class="gchip">${list.length}</span></summary>
      ${list.map((c) => `<div class="tr" data-id="${esc(c.id)}"><span><b>${esc(c.abbrev)}</b> — ${esc(c.journalName)} <em>(seperti ${esc(c.layout.toUpperCase())}, ${esc(c.created || "")})</em></span>
        <span class="tn"><button type="button" class="linkbtn cj-dl">unduh kerangka</button> · <button type="button" class="linkbtn cj-del">hapus</button></span></div>`).join("")}
      <p class="hint m0">Jurnal tambahan tersimpan di add-in pada komputer/akun ini. "Unduh kerangka" untuk cadangan atau dibagikan.</p></details>`;
    host.querySelectorAll(".tr").forEach((row) => {
      const id = row.dataset.id, cj = customJournals()[id];
      row.querySelector(".cj-dl").addEventListener("click", async () => {
        try {
          const b = await SKDB.get(id);
          if (!b) throw new Error("kerangka tidak ditemukan");
          const a = document.createElement("a");
          a.href = URL.createObjectURL(new Blob([b], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
          a.download = `kerangka_${cj.abbrev}.docx`; document.body.appendChild(a); a.click();
          setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
        } catch (e) { toast("Gagal mengunduh: " + errMsg(e), "err"); }
      });
      const del = row.querySelector(".cj-del");
      del.addEventListener("click", async () => {
        if (!del.dataset.sure) { del.dataset.sure = "1"; del.textContent = "klik lagi untuk menghapus"; setTimeout(() => { delete del.dataset.sure; del.textContent = "hapus"; }, 4000); return; }
        await SKDB.del(id);
        delete customJournals()[id];
        saveStore();
        initGenJournals();
        toast(`Jurnal ${cj.abbrev} dihapus dari Templating. Profil "${cj.profileName}" tetap ada di daftar template (hapus di tab Template bila tidak dipakai).`, "ok", 6000);
      });
    });
  }
  function initGenJournals(select) {
    const sel = $("#genJournal");
    const cur = select || sel.value;
    sel.innerHTML = genBases().map((b) => `<option value="${esc(b.base)}"${b.ready ? "" : " disabled"}>${esc(b.name)}${b.ready ? "" : " — segera"}</option>`).join("");
    if (cur && [...sel.options].some((o) => o.value === cur && !o.disabled)) sel.value = cur;
    renderCustomList();
  }

  function initGen() {
    const sel = $("#genJournal");
    const act = state.profile && state.profile.base;
    const actCustom = state.profile && state.profile.custom && customJournals()[state.profile.custom.id] ? "custom:" + state.profile.custom.id : "";
    initGenJournals(actCustom || (act && window.TplDocgen && window.TplDocgen.SKELETONS[act] ? act : ""));
    // tambah jurnal dari file contoh
    aj.useOpen = false; ajRenderSrc();
    $("#ajPick").addEventListener("click", () => $("#ajFile").click());
    $("#ajUseOpen").addEventListener("click", () => { aj.useOpen = true; aj.file = null; ajRenderSrc(); });
    $("#ajFile").addEventListener("change", (e) => {
      const f = e.target.files && e.target.files[0];
      e.target.value = "";
      if (!f) return;
      if (!/\.docx$/i.test(f.name)) { toast("Pilih file Word .docx.", "err"); return; }
      aj.file = f; aj.useOpen = false; ajRenderSrc(); ajRead();
    });
    $("#ajRead").addEventListener("click", ajRead);
    gen.useOpen = state.inWord;
    genRenderSrc();
    $("#genPick").addEventListener("click", () => $("#genFile").click());
    $("#genUseOpen").addEventListener("click", () => { gen.useOpen = true; gen.file = null; gen.a = null; genRenderSrc(); genRenderCheck(); genCheck(); });
    $("#genFile").addEventListener("change", (e) => {
      const f = e.target.files && e.target.files[0];
      e.target.value = "";
      if (!f) return;
      if (!/\.docx$/i.test(f.name)) { toast("Pilih file Word .docx (bukan .doc/.pdf).", "err"); return; }
      gen.file = f; gen.useOpen = false; gen.a = null;
      genRenderSrc(); genCheck();
    });
    sel.addEventListener("change", () => { gen.result = null; $("#genResult").innerHTML = ""; if (gen.a) genCheck(); });
    $("#genCheck").addEventListener("click", genCheck);
    $("#genRun").addEventListener("click", genRun);
    // periksa otomatis saat tab dibuka pertama kali (di Word)
    document.querySelector('.tab[data-tab="gen"]').addEventListener("click", () => { if (!gen.checkedOnce && state.inWord) { gen.checkedOnce = true; genCheck(); } });
  }

  /* ---------------- start ---------------- */
  function boot(inWord) {
    state.inWord = inWord;
    loadStore();
    $("#profileLabel").textContent = state.store.active;
    $("#notInWord").classList.toggle("hidden", inWord);
    state.open[state.profile.sections[0] && state.profile.sections[0].key] = true;
    initTabs(); initMode(); initProfiles(); initMath(); initWhole(); initGen();
    renderTemplate(); renderSections(); renderLimits(); renderCounts(null);
    $("#insertAll").addEventListener("click", () => doInsert(state.profile.sections.map((s) => s.key)));
    $("#undoLast").addEventListener("click", doUndo);
    $("#wipeAll").addEventListener("click", () => doWipe(state.profile.sections.filter((x) => x.kind !== "abstract").map((x) => x.key)));
    $("#recount").addEventListener("click", recount);
    $("#runCheck").addEventListener("click", runCheck);
    if (inWord) refreshScan().then(renderSections);
    if (state.store.upgraded && state.store.upgraded.length) {
      toast(`Template ${state.store.upgraded.join(", ")} diperbarui ke format terbaru.`, "ok", 6000);
      delete state.store.upgraded;
      saveStore();
    }
  }

  if (typeof Office !== "undefined" && Office.onReady) {
    let booted = false;
    Office.onReady((info) => {
      const inWord = !!(info && info.host === Office.HostType.Word);
      if (!booted) { booted = true; boot(inWord); return; }
      // Word terlambat siap (mis. > 2,5 detik saat pertama dibuka): aktifkan mode Word
      if (inWord && !state.inWord) {
        state.inWord = true;
        $("#notInWord").classList.add("hidden");
        if (!gen.file) { gen.useOpen = true; genRenderSrc(); }
        refreshScan().then(renderSections);
      }
    });
    // di luar Office, onReady kadang tidak terpanggil — tampilkan pratinjau, tetapi tetap tunggu Word
    setTimeout(() => { if (!booted) { booted = true; boot(false); } }, 2500);
  } else {
    document.addEventListener("DOMContentLoaded", () => boot(false));
  }

  // untuk pengujian
  window.__tplState = state;
  window.__tplGen = gen;
})();
