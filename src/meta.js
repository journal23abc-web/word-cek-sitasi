/*
 * TplMeta — membaca data halaman depan naskah (judul, penulis, afiliasi, e-mail, abstrak, keywords, riwayat artikel)
 * dan memisahkan baris penulis vs instansi (kata kunci instansi + nama negara di akhir baris).
 * Murni JavaScript, bisa diuji di Node.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.TplMeta = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  /* ---------------- daftar negara (nama Inggris, Indonesia, singkatan umum) ---------------- */
  const COUNTRIES = ("Afghanistan|Albania|Algeria|Andorra|Angola|Argentina|Armenia|Australia|Austria|Azerbaijan|Bahamas|Bahrain|Bangladesh|Barbados|Belarus|Belgium|Belize|Benin|Bhutan|Bolivia|Bosnia and Herzegovina|Botswana|Brazil|Brunei|Brunei Darussalam|Bulgaria|Burkina Faso|Burundi|Cambodia|Cameroon|Canada|Cape Verde|Chad|Chile|China|PR China|P.R. China|People's Republic of China|Colombia|Comoros|Congo|Costa Rica|Croatia|Cuba|Cyprus|Czech Republic|Czechia|Denmark|Djibouti|Dominican Republic|Ecuador|Egypt|El Salvador|Eritrea|Estonia|Eswatini|Ethiopia|Fiji|Finland|France|Gabon|Gambia|Georgia|Germany|Ghana|Greece|Guatemala|Guinea|Guyana|Haiti|Honduras|Hong Kong|Hungary|Iceland|India|Indonesia|Iran|Iraq|Ireland|Israel|Italy|Ivory Coast|Côte d'Ivoire|Jamaica|Japan|Jordan|Kazakhstan|Kenya|Kosovo|Kuwait|Kyrgyzstan|Laos|Latvia|Lebanon|Lesotho|Liberia|Libya|Lithuania|Luxembourg|Macau|Macao|Madagascar|Malawi|Malaysia|Maldives|Mali|Malta|Mauritania|Mauritius|Mexico|Moldova|Monaco|Mongolia|Montenegro|Morocco|Mozambique|Myanmar|Namibia|Nepal|Netherlands|The Netherlands|New Zealand|Nicaragua|Niger|Nigeria|North Macedonia|Norway|Oman|Pakistan|Palestine|Panama|Papua New Guinea|Paraguay|Peru|Philippines|Poland|Portugal|Qatar|Romania|Russia|Russian Federation|Rwanda|Saudi Arabia|Kingdom of Saudi Arabia|Senegal|Serbia|Sierra Leone|Singapore|Slovakia|Slovenia|Somalia|South Africa|South Korea|Korea|Republic of Korea|South Sudan|Spain|Sri Lanka|Sudan|Suriname|Sweden|Switzerland|Syria|Taiwan|Tajikistan|Tanzania|Thailand|Timor-Leste|Timor Leste|Togo|Trinidad and Tobago|Tunisia|Turkey|Türkiye|Turkiye|Turkmenistan|Uganda|Ukraine|United Arab Emirates|UAE|United Kingdom|UK|England|Scotland|Wales|United States|United States of America|USA|U.S.A.|US|Uruguay|Uzbekistan|Venezuela|Vietnam|Viet Nam|Yemen|Zambia|Zimbabwe|" +
    "Arab Saudi|Belanda|Jepang|Jerman|Korea Selatan|Malaysia|Mesir|Perancis|Prancis|Singapura|Tiongkok|Inggris|Amerika Serikat|Turki|Filipina|Thailand|Vietnam|Australia|Brunei Darussalam").split("|");
  const normC = (s) => String(s).toLowerCase().replace(/[.’']/g, "").replace(/\s+/g, " ").trim();
  const COUNTRY_SET = new Set(COUNTRIES.map(normC));
  /** nama negara bila ada di salah satu segmen (dipisah koma) — paling sering di akhir baris */
  function countryOf(text) {
    const segs = String(text).replace(/[.;:)\]\s]+$/, "").split(/\s*[,;–—]\s*|\s{2,}/).map(normC).filter(Boolean);
    for (let i = segs.length - 1; i >= 0; i--) {
      if (COUNTRY_SET.has(segs[i])) return segs[i];
      // "Pretoria South Africa" (tanpa koma): cek 1–4 kata terakhir
      const w = segs[i].split(" ");
      for (let n = Math.min(4, w.length); n >= 1; n--) { const tail = w.slice(-n).join(" "); if (COUNTRY_SET.has(tail) && (n > 1 || i === segs.length - 1)) return tail; }
    }
    return null;
  }
  const INST = /\b(univers\w*|universit\p{L}*|hochschule|escuela|école|ecole|instituto|istituto|universitas|universiti|univ\.|institut\w*|college|colleges|school|faculty|fakultas|department|dept\.?|departemen|jurusan|program studi|prodi|study program|polytechnic|politeknik|academy|akademi|sekolah tinggi|stkip|stie|stmik|iain|uin|iain|hospital|rumah sakit|centre|center|laborator\w*|lab|ministry|kementerian|council|agency|badan|foundation|yayasan|researcher|research (?:group|unit|institute|centre|center)|lembaga|division|campus|kampus|postgraduate|pascasarjana|graduate school|madrasah|high school|dinas|puskesmas|corporation|company|ltd|inc\.?|bank|authority|government|municipal|province|provinsi|kabupaten|regency)\b/iu;
  const HEADER = /^(article\s+(info(rmation)?|history)|keywords?|key\s*words|kata\s+kunci|abstract|abstrak|to\s+cite|cite\s+this|how\s+to\s+cite|this\s+is\s+an\s+open\s+access|open\s+access|original\s+(research\s+)?article|research\s+article|review\s+article|article\s+type|cc\s+by|copyright|©|doi\s*:|https?:\/\/doi)/i;
  const DEGREE = /^(ph\.?\s?d\.?|dr\.?|prof\.?|m\.?\s?sc\.?|msc|b\.?\s?sc\.?|ma|m\.?a\.?|mba|m\.?ed\.?|ed\.?d\.?|m\.?pd\.?|s\.?pd\.?|m\.?si\.?|s\.?si\.?|m\.?kom\.?|s\.?kom\.?|m\.?m\.?|s\.?e\.?|m\.?t\.?|s\.?t\.?|m\.?h\.?|s\.?h\.?|m\.?ag\.?|lc\.?|m\.?phil\.?|md|rn|cpa|ak\.?)$/i;
  const MARK = /[*†‡§¶#✉🖂✝]/u;
  const EMAIL = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g;
  const ZW = /[​-‍﻿]/g;

  const clean = (s) => String(s || "").replace(ZW, "").replace(/ /g, " ").replace(/\s+/g, " ").trim();
  const runsText = (runs) => clean((runs || []).map((r) => r.text).join(""));

  /* ---------------- jenis baris ---------------- */
  function isNameChunk(s) {
    s = clean(s).replace(/[\d*†‡§¶#✉🖂✝]+$/u, "").trim();
    if (!s || s.length > 60 || /\d/.test(s) || /@/.test(s)) return false;
    if (DEGREE.test(s)) return true; // gelar (dibuang belakangan)
    const w = s.split(" ");
    if (w.length > 6) return false;
    const PART = /^(van|von|der|den|de|del|della|da|dos|das|di|du|la|le|bin|binti|bt|al|el|ibn|abu|ben|ter|ten|y|e)$/i;
    let caps = 0;
    for (const x of w) {
      if (PART.test(x)) continue;
      if (/^[\p{Lu}][\p{L}'’.-]*$/u.test(x) || /^[\p{Lu}]\.$/u.test(x) || /^[\p{Lu}][\p{Ll}]+-[\p{Lu}][\p{Ll}]+$/u.test(x)) caps++;
      else return false;
    }
    return caps >= 1;
  }
  /** kelas satu baris teks: header | email | history | keywords | affil | authors | other */
  function classifyLine(text) {
    const t = clean(text);
    if (!t) return "empty";
    if (/^(received|revised|accepted|published|available online)\b/i.test(t) || /^\(?\s*received\s*:/i.test(t)) return "history";
    if (/^(keywords?|key\s*words|kata\s+kunci)\b\s*[:.–—-]?\s*\S/i.test(t)) return "keywords";
    if (HEADER.test(t)) return "header";
    if (t.length > 300 || words(t) > 45) return "long"; // paragraf panjang = abstrak/isi, bukan nama/instansi
    if (/^orcid\b|orcid\.org\/\d/i.test(t) && !INST.test(t)) return "orcid";
    if (/^(\*|†)?\s*(correspond\w*|correspondence|e-?mail|email|surel)\b/i.test(t) || (EMAIL.test(t) && (EMAIL.lastIndex = 0, t.replace(EMAIL, "").replace(/[\s,;:()]/g, "").length < 4))) { EMAIL.lastIndex = 0; return "email"; }
    EMAIL.lastIndex = 0;
    const stripped = stripAffNum(t).text;
    if (INST.test(stripped) || countryOf(stripped)) return "affil";
    const chunks = splitNames(t);
    if (chunks.length && chunks.every((c) => isNameChunk(c.name) || DEGREE.test(c.name))) return "authors";
    return "other";
  }
  function stripAffNum(t) {
    const m = /^\s*((?:\d+|[a-z]|[*†‡§])(?:\s*[,–-]\s*(?:\d+|[a-z]))*)[.)]?\s*(?=[\p{Lu}])/u.exec(t);
    if (m && /\d/.test(m[1])) return { nums: expandNums(m[1]), text: t.slice(m[0].length).trim() };
    return { nums: [], text: t };
  }
  const expandNums = (s) => {
    const out = [];
    String(s).split(/\s*,\s*/).forEach((p) => {
      const r = /^(\d+)\s*[–-]\s*(\d+)$/.exec(p);
      if (r) for (let k = +r[1]; k <= +r[2] && k < 50; k++) out.push(k);
      else if (/^\d+$/.test(p)) out.push(+p);
    });
    return out;
  };
  /** pecah baris penulis menjadi {name, marks} — tanda (angka/bintang) diambil dari superskrip atau angka menempel */
  function splitNames(input) {
    // input: string atau runs
    let s = "";
    if (Array.isArray(input)) input.forEach((r) => { s += r.sup ? "⟦" + r.text + "⟧" : r.text; });
    else s = String(input);
    s = s.replace(ZW, "").replace(/ /g, " ");
    // angka menempel tanpa superskrip: "Willie1", "Garba1*,"
    s = s.replace(/([\p{L}.)])((?:\d+|[*†‡§✉🖂])(?:\s*,\s*\d+)*\*?)(?=\s*(?:,|;|&|\band\b|$|\s))/gu, "$1⟦$2⟧");
    const out = [];
    const parts = s.split(/\s*(?:;|&|\band\b|\bdan\b|,(?![^⟦]*⟧))\s*/);
    for (let p of parts) {
      p = p.trim();
      if (!p) continue;
      let marks = "";
      p = p.replace(/⟦([^⟧]*)⟧/g, (m, x) => { marks += x; return ""; }).trim();
      p = p.replace(/\s*([*†‡§¶#✉🖂✝]+)\s*/gu, (m, x) => { marks += x; return " "; }).trim();
      // tanda tanpa nama (mis. "⟦2⟧" terpisah oleh koma) → milik nama sebelumnya
      if (!p) { if (out.length) out[out.length - 1].marks += marks; continue; }
      if (DEGREE.test(p.replace(/\s+/g, ""))) { if (out.length) out[out.length - 1].marks += marks; continue; }
      p = p.replace(/^(prof\.?|dr\.?)\s+/i, "").trim();
      out.push({ name: p, marks });
    }
    return out;
  }
  const titleCaseName = (n) => (n === n.toUpperCase() && /[A-Z]{2}/.test(n) ? n.toLowerCase().replace(/(^|[\s'’-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()) : n);

  /* ---------------- tanggal ---------------- */
  const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
  const MON_ID = { januari: 1, februari: 2, pebruari: 2, maret: 3, april: 4, mei: 5, juni: 6, juli: 7, agustus: 8, september: 9, oktober: 10, november: 11, nopember: 11, desember: 12 };
  function monthNum(w) {
    w = w.toLowerCase().replace(/\.$/, "");
    if (MON_ID[w]) return MON_ID[w];
    const i = MONTHS.findIndex((m) => m.startsWith(w.slice(0, 3)) && (w.length <= 4 || m.startsWith(w) || w.startsWith(m)));
    return i >= 0 && w.length >= 3 ? i + 1 : 0;
  }
  /** "Jun, 01 2026" / "25-06-2026" / "30.06.2026" / "2026-06-25" / "30 June 2026" → "June 25, 2026"; null bila kosong/xx */
  function normDate(s) {
    s = clean(s).replace(/^[:\s]+/, "").replace(/[;,.)\s]+$/, "");
    if (!s || /x{2}|_{2}|\?\?|^-+$|^(dd|mm)/i.test(s)) return null;
    let d, m, y, r;
    if ((r = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s))) [y, m, d] = [+r[1], +r[2], +r[3]];
    else if ((r = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(s))) { [d, m, y] = [+r[1], +r[2], +r[3]]; if (m > 12 && d <= 12) [d, m] = [m, d]; }
    else if ((r = /^(\d{1,2})(?:st|nd|rd|th)?\s+([\p{L}.]+),?\s+(\d{4})$/u.exec(s))) [d, m, y] = [+r[1], monthNum(r[2]), +r[3]];
    else if ((r = /^([\p{L}.]+)[\s,]+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/u.exec(s))) [m, d, y] = [monthNum(r[1]), +r[2], +r[3]];
    else return s; // tidak dikenali: pakai apa adanya
    if (!m || m > 12 || !d || d > 31) return s;
    return `${MONTHS[m - 1][0].toUpperCase() + MONTHS[m - 1].slice(1)} ${d}, ${y}`;
  }
  function parseHistory(text, into) {
    const re = /(received|revised|accepted|published|available online)\s*:?\s*([^;()]*?)(?=\s*[;(),]?\s*(?:received|revised|accepted|published|available online)\b|\s*[)]?\s*$)/gi;
    let m, n = 0;
    while ((m = re.exec(clean(text)))) {
      const k = m[1].toLowerCase().startsWith("avail") ? "published" : m[1].toLowerCase();
      const v = normDate(m[2]);
      if (v && !into[k]) into[k] = v;
      n++;
    }
    return n;
  }

  /* ---------------- abstrak: rapikan run ---------------- */
  const LABEL = /^([\p{Lu}][\p{L}\/& ]{2,40}?)\s*([–—:-])\s+/u;
  function cleanAbstractPara(runs) {
    runs = (runs || []).map((r) => ({ text: r.text.replace(ZW, ""), b: !!r.b, i: !!r.i, sup: !!r.sup, sub: !!r.sub }));
    const txt = runs.map((r) => r.text).join("");
    const tot = txt.replace(/\s/g, "").length || 1;
    const share = (k) => runs.filter((r) => r[k]).map((r) => r.text).join("").replace(/\s/g, "").length / tot;
    const allB = share("b") > 0.8, allI = share("i") > 0.8;
    runs.forEach((r) => { if (allB) r.b = false; if (allI) r.i = false; });
    // label abstrak terstruktur (Purpose – …) dibuat bold
    const lm = LABEL.exec(txt);
    if (lm && lm[1].split(" ").length <= 4) {
      const L = lm[0].length;
      const out = [];
      let pos = 0;
      runs.forEach((r) => {
        const a = pos, b = pos + r.text.length; pos = b;
        if (b <= L) out.push(Object.assign({}, r, { b: true }));
        else if (a >= L) out.push(Object.assign({}, r, { b: false }));
        else { out.push(Object.assign({}, r, { text: r.text.slice(0, L - a), b: true })); out.push(Object.assign({}, r, { text: r.text.slice(L - a), b: false })); }
      });
      runs = out;
    }
    // spasi ganda
    runs.forEach((r) => { r.text = r.text.replace(/\s{2,}/g, " "); });
    if (runs.length) { runs[0].text = runs[0].text.replace(/^\s+/, ""); runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, ""); }
    return runs.filter((r) => r.text);
  }
  const words = (s) => (clean(s).match(/\S+/g) || []).length;

  /* ---------------- kata kunci ---------------- */
  function splitKeywords(s) {
    s = clean(s).replace(/^(keywords?|key\s*words|kata\s+kunci)\s*[:.–—-]?\s*/i, "").replace(/[.;,\s]+$/, "");
    if (!s) return [];
    const parts = /;/.test(s) ? s.split(/\s*;\s*/) : /,/.test(s) ? s.split(/\s*,\s*/) : s.split(/\s{2,}|\s*[•·|]\s*/);
    return parts.map((x) => x.replace(/^[.;,\s]+|[.;,\s]+$/g, "")).filter(Boolean); // huruf besar/kecil mengikuti naskah; gaya jurnal diterapkan saat dokumen dibuat
  }

  /** angka superskrip Unicode ("Raspati¹*", "¹ Faculty …") → run superskrip biasa, agar dibaca seperti format Word */
  const SUPMAP = { "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9", "˒": ",", "⁺": "" };
  function supDigits(runs) {
    if (!(runs || []).some((r) => /[⁰¹²³⁴⁵⁶⁷⁸⁹]/.test(r.text || ""))) return runs;
    const out = [];
    runs.forEach((r) => {
      String(r.text || "").split(/([⁰¹²³⁴⁵⁶⁷⁸⁹˒]+)/).forEach((part, k) => {
        if (!part) return;
        if (k % 2) out.push(Object.assign({}, r, { text: part.replace(/./g, (c) => SUPMAP[c] || c), sup: true }));
        else out.push(Object.assign({}, r, { text: part }));
      });
    });
    return out;
  }

  /* ---------------- baca halaman depan ---------------- */
  /**
   * map: hasil TplDocgen.mapSections ({front: [blok], abstract: [blok]})
   * return meta { title, authors:[{name, aff:[n], corresponding}], affiliations:[teks], email, keywords:[], abstract:[[runs]], history:{received,revised,accepted}, cite:{} , found:{...} }
   */
  function extractMeta(map) {
    const lines = [];
    const push = (runs, pos) => { runs = supDigits(runs); const t = runsText(runs); if (t) lines.push({ runs, text: t, pos }); };
    (map.front || []).forEach((b, bi) => {
      if (b.kind === "p") push(b.runs, { b: bi });
      else if (b.kind === "table") (b.rich || []).forEach((row, r) => { let c0 = 0; row.forEach((c) => { (c.paras || []).forEach((ps, pi) => push(ps, { b: bi, r, c: c0, p: pi, cell: bi + ":" + r + ":" + c0 })); c0 += c.span || 1; }); });
    });
    const meta = { title: "", authors: [], affiliations: [], email: "", keywords: [], abstract: [], history: {}, found: {} };
    // judul
    let ti = lines.findIndex((l) => l.text.length >= 15 && !HEADER.test(l.text) && classifyLine(l.text) !== "header" && !/@/.test(l.text) && !/^(running\s+head|short\s+title|title\s*:)/i.test(l.text));
    if (ti >= 0) {
      let tt = lines[ti].text;
      // judul terpotong menjadi dua paragraf berurutan (sama-sama bold, baris pertama tanpa titik)
      const nx = lines[ti + 1];
      if (nx && !nx.pos.cell && !lines[ti].pos.cell && classifyLine(nx.text) === "other" && nx.runs.every((r) => r.b || !r.text.trim()) && lines[ti].runs.every((r) => r.b || !r.text.trim()) && nx.text.length < 120) { tt += " " + nx.text; lines.splice(ti + 1, 1); }
      meta.title = titleCaseName(tt.replace(/^title\s*:\s*/i, ""));
      lines.splice(ti, 1);
    }
    // keadaan header dalam sel/urutan: KEYWORDS / ARTICLE HISTORY / ABSTRACT
    let mode = null, lastCell = undefined;
    const people = [];
    lines.forEach((l, k) => {
      if (l.pos.cell !== lastCell) { mode = null; lastCell = l.pos.cell; }
      const t = l.text, cls = classifyLine(t);
      if (cls === "header") {
        if (/^(keywords?|key\s*words|kata\s+kunci)/i.test(t)) { mode = "kw"; const rest = splitKeywords(t); if (rest.length) meta.keywords.push(...rest); }
        else if (/^article\s+history/i.test(t)) mode = "hist";
        else if (/^(abstract|abstrak)\b/i.test(t)) { mode = "abs"; const rest = t.replace(/^(abstract|abstrak)\s*[:.–—-]?\s*/i, ""); if (rest.length > 40) meta.abstract.push(cleanAbstractPara(dropPrefix(l.runs, t.length - rest.length))); }
        else mode = null;
        return;
      }
      if (cls === "history") { parseHistory(t, meta.history); mode = "hist"; return; }
      if (cls === "keywords") { meta.keywords.push(...splitKeywords(t)); mode = "kw"; return; }
      if (mode === "kw" && t.length < 200 && cls !== "email") { meta.keywords.push(...splitKeywords(t)); return; }
      if (mode === "abs" || cls === "long") { meta.abstract.push(cleanAbstractPara(l.runs)); mode = "abs"; return; }
      if (cls === "email" || EMAIL.test(t)) {
        EMAIL.lastIndex = 0;
        const em = (t.match(EMAIL) || [])[0];
        if (em) people.push({ kind: "email", email: em, corr: /correspond|\*/i.test(t), text: t, pos: l.pos });
        // baris afiliasi yang juga memuat e-mail / ORCID
        const rest = t.replace(EMAIL, "").replace(/https?:\/\/\S+|orcid\s*:?\s*[\d-]+X?/gi, "").replace(/(\*?\s*(correspond\w*\s*(author)?|correspondence\s*author|e-?mail|email)\s*[:：]?)/gi, "").replace(/\s*[,;]\s*(?=[,;]|$)/g, "").replace(/[,;:\s]+$/, "").trim();
        if (rest.length > 8 && (INST.test(rest) || countryOf(rest))) people.push({ kind: "affil", text: rest, runs: null, pos: l.pos });
        EMAIL.lastIndex = 0;
        return;
      }
      if (cls === "orcid") return;
      if (cls === "affil") { people.push({ kind: "affil", text: t.replace(/,?\s*https?:\/\/\S+/g, "").replace(/,?\s*orcid\s*:?\s*[\d-]+X?/gi, "").trim(), runs: l.runs, pos: l.pos }); return; }
      if (cls === "authors") { people.push({ kind: "authors", text: t, runs: l.runs, pos: l.pos }); return; }
    });
    // abstrak dari bagian ABSTRACT (heading biasa) yang dikumpulkan mapSections
    (map.abstract || []).forEach((b) => {
      if (b.kind !== "p") return;
      const t = runsText(b.runs);
      if (!t) return;
      const c = classifyLine(t);
      if (c === "keywords" || (/^(keywords?|key\s*words|kata\s+kunci)\b/i.test(t))) { meta.keywords.push(...splitKeywords(t)); return; }
      if (c === "history") { parseHistory(t, meta.history); return; }
      if (/^(abstract|abstrak)\s*$/i.test(t)) return;
      meta.abstract.push(cleanAbstractPara(b.runs));
    });
    meta.abstract = meta.abstract.filter((p) => p.length);
    // keywords unik
    const seen = new Set();
    meta.keywords = meta.keywords.filter((k) => { const n = k.toLowerCase(); if (seen.has(n)) return false; seen.add(n); return true; });
    Object.assign(meta, pairPeople(people));
    meta.found = {
      title: !!meta.title, authors: meta.authors.length > 0, affiliations: meta.affiliations.length > 0, email: !!meta.email,
      abstract: meta.abstract.length > 0, keywords: meta.keywords.length > 0,
      history: !!(meta.history.received || meta.history.revised || meta.history.accepted),
    };
    return meta;
  }
  function dropPrefix(runs, n) {
    const out = [];
    let pos = 0;
    (runs || []).forEach((r) => { const a = pos, b = pos + r.text.length; pos = b; if (b <= n) return; out.push(Object.assign({}, r, { text: a >= n ? r.text : r.text.slice(n - a) })); });
    return out;
  }

  /**
   * gabungkan baris penulis/afiliasi/e-mail menjadi daftar penulis + afiliasi bernomor.
   * Pola yang dikenali: superskrip angka (Nama¹ … ¹Instansi), bergantian (Nama, Instansi, Nama, Instansi),
   * dan tabel penulis (nama di sel atas, instansinya di sel bawah pada kolom yang sama).
   */
  function pairPeople(items) {
    const authors = [], affs = [], affKey = new Map();
    let email = "", corrName = "";
    const addAff = (text) => {
      const t = clean(text).replace(/^[,;.\s]+|[,;\s]+$/g, "");
      if (!t) return 0;
      const k = normC(t).replace(/[^a-z0-9]/g, "");
      if (affKey.has(k)) return affKey.get(k);
      affs.push(t); affKey.set(k, affs.length);
      return affs.length;
    };
    // sel tabel afiliasi yang terpecah beberapa paragraf ("Universitas Musamus," / "Merauke, Indonesia") → satu baris
    const merged = [];
    items.forEach((it) => {
      const prev = merged[merged.length - 1];
      if (it.kind === "affil" && prev && prev.kind === "affil" && it.pos.cell && prev.pos.cell === it.pos.cell && !stripAffNum(it.text).nums.length) { prev.text = prev.text.replace(/[,\s]+$/, "") + ", " + it.text; return; }
      merged.push(Object.assign({}, it));
    });
    // e-mail
    const em = merged.find((x) => x.kind === "email" && x.corr) || merged.find((x) => x.kind === "email");
    if (em) { email = em.email; const nm = /correspond\w*(?:\s+author)?\s*[:：]\s*([^,(@]+?)\s*(?:[,(]|$)/i.exec(em.text); if (nm && isNameChunk(nm[1]) && !EMAIL.test(nm[1])) corrName = nm[1].trim(); EMAIL.lastIndex = 0; }

    // afiliasi bernomor
    const numbered = new Map();
    merged.filter((x) => x.kind === "affil").forEach((x) => {
      let nums = [], text = x.text;
      let ns = 0;
      while (x.runs && ns < x.runs.length && (x.runs[ns].sup || !x.runs[ns].text.trim()) && /^[\d,\s–-]*$/.test(x.runs[ns].text)) ns++;
      if (ns && /\d/.test(x.runs.slice(0, ns).map((r) => r.text).join(""))) { nums = expandNums(x.runs.slice(0, ns).map((r) => r.text).join("").replace(/\s/g, "")); text = clean(x.runs.slice(ns).map((r) => r.text).join("")); }
      else { const s = stripAffNum(x.text); nums = s.nums; text = s.text; }
      x.nums = nums; x.clean = text;
      nums.forEach((n) => numbered.set(n, text));
    });
    // penulis
    merged.forEach((x, idx) => {
      if (x.kind !== "authors") return;
      splitNames(x.runs || x.text).forEach((c) => {
        if (DEGREE.test(c.name.replace(/\s+/g, ""))) return;
        const nums = expandNums((c.marks.match(/\d+(?:\s*[,–-]\s*\d+)*/g) || []).join(","));
        authors.push({ name: titleCaseName(c.name.replace(/[,;]+$/, "")), nums, corresponding: MARK.test(c.marks), _idx: idx, _pos: x.pos });
      });
    });
    const affItems = merged.filter((x) => x.kind === "affil");
    if (numbered.size && authors.some((a) => a.nums.length)) {
      // pola superskrip
      const order = [...numbered.keys()].sort((a, b) => a - b);
      order.forEach((n) => addAff(numbered.get(n)));
      authors.forEach((a) => { a.aff = [...new Set((a.nums.length ? a.nums : [order[0]]).map((n) => (numbered.has(n) ? addAff(numbered.get(n)) : 0)).filter(Boolean))]; });
      affItems.filter((x) => !x.nums.length).forEach((x) => addAff(x.clean));
    } else {
      // tabel: nama di sel (r,c), instansi di sel (r+1,c)
      const byCell = new Map();
      affItems.forEach((x) => { if (x.pos.cell) byCell.set(x.pos.b + ":" + x.pos.r + ":" + x.pos.c, x); });
      authors.forEach((a) => {
        if (!a._pos.cell) return;
        const below = byCell.get(a._pos.b + ":" + (a._pos.r + 1) + ":" + a._pos.c);
        if (below) { a.aff = [addAff(below.clean)]; below.used = true; }
      });
      // bergantian / urutan: instansi berlaku untuk penulis sebelumnya yang belum punya instansi
      let pending = [];
      merged.forEach((x, idx) => {
        if (x.kind === "authors") authors.filter((a) => a._idx === idx && !a.aff).forEach((a) => pending.push(a));
        else if (x.kind === "affil" && !x.used) {
          const n = addAff(x.clean);
          if (pending.length) { pending.forEach((a) => (a.aff = [n])); pending = []; }
        }
      });
      // sisa: satu instansi untuk semua, atau berurutan
      const rest = authors.filter((a) => !a.aff || !a.aff.length);
      if (rest.length && affs.length === 1) rest.forEach((a) => (a.aff = [1]));
      else if (rest.length && affs.length) rest.forEach((a, i) => (a.aff = [Math.min(i + 1, affs.length)]));
    }
    authors.forEach((a) => { a.aff = (a.aff || []).filter(Boolean); delete a.nums; delete a._idx; delete a._pos; });
    if (corrName) authors.forEach((a) => { if (normC(a.name) === normC(corrName)) a.corresponding = true; });
    if (authors.length && !authors.some((a) => a.corresponding)) authors[0].corresponding = true;
    return { authors, affiliations: affs, email };
  }

  /** isian manual: teks bebas (satu baris per penulis/instansi) → penulis & instansi dipisah otomatis */
  function parsePeopleText(text) {
    const items = [];
    const SUP = { "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9", "⁺": "", "˒": "," };
    String(text || "").split(/\r?\n/).forEach((ln, i) => {
      const t = clean(ln.replace(/[⁰¹²³⁴⁵⁶⁷⁸⁹˒]/g, (c) => SUP[c]));
      if (!t) return;
      const c = classifyLine(t);
      const pos = { b: i };
      if (c === "email") { const em = (t.match(EMAIL) || [])[0]; EMAIL.lastIndex = 0; if (em) items.push({ kind: "email", email: em, corr: true, text: t, pos }); return; }
      // "Nama – Instansi" / "Nama (Instansi)" / "Nama, Instansi, Negara" dalam satu baris
      const m = /^(.+?)\s*(?:[–—|(]|\s-\s)\s*(.+?)\)?$/.exec(t) || /^([^,]+?),\s*(.+)$/.exec(t);
      if (m && (INST.test(m[2]) || countryOf(m[2])) && !INST.test(m[1]) && splitNames(m[1]).length === 1 && isNameChunk(splitNames(m[1])[0].name)) { items.push({ kind: "authors", text: m[1], runs: null, pos }); items.push({ kind: "affil", text: m[2], runs: null, pos }); return; }
      if (c === "affil") { items.push({ kind: "affil", text: t, runs: null, pos }); return; }
      if (c === "authors" || c === "other") {
        const n = splitNames(t);
        if (n.length && n.every((x) => isNameChunk(x.name))) items.push({ kind: "authors", text: t, runs: null, pos });
        else items.push({ kind: "affil", text: t, runs: null, pos });
      }
    });
    return pairPeople(items);
  }

  /* ---------------- To cite (APA 7) ---------------- */
  const LOWER = /^(a|an|the|and|but|or|nor|for|so|yet|as|at|by|in|of|off|on|per|to|up|via|with|from|into|onto|over|than|vs\.?)$/i;
  function apaName(full) {
    const w = clean(full).replace(/,.*$/, "").split(" ").filter(Boolean);
    if (w.length === 1) return w[0];
    let si = w.length - 1;
    const PART = /^(van|von|der|den|de|del|della|da|dos|das|di|du|la|le|bin|binti|al|el|ter|ten)$/i;
    while (si > 1 && PART.test(w[si - 1])) si--;
    const sur = w.slice(si).join(" ");
    const ini = w.slice(0, si).map((x) => x.split("-").map((y) => y.replace(/\./g, "")[0].toUpperCase() + ".").join("-")).join(" ");
    return `${sur}, ${ini}`;
  }
  function apaAuthors(names) {
    const a = names.map(apaName);
    if (!a.length) return "";
    if (a.length === 1) return a[0];
    if (a.length <= 20) return a.slice(0, -1).join(", ") + ", & " + a[a.length - 1];
    return a.slice(0, 19).join(", ") + ", … " + a[a.length - 1];
  }
  /** kalimat (sentence case) untuk judul di To cite: akronim, nama negara/bangsa, dan kata ber-huruf besar di tengah dipertahankan */
  function sentenceCase(t) {
    let first = true;
    return clean(t).split(/(\s+)/).map((w) => {
      if (/^\s+$/.test(w)) return w;
      const core = w.replace(/^[^\p{L}]+|[^\p{L}]+$/gu, "");
      let out = w;
      const keep = !core || /\p{Lu}.*\p{Lu}/u.test(core) || /\d/.test(core) || /^\p{Ll}/u.test(core) === false && (COUNTRY_SET.has(normC(core)) || /^(I|AI|ICT|STEM|COVID|English|Indonesian|Malaysian|Nigerian|Chinese|Korean|Japanese|Islamic|Muslim|Arabic|African|Asian|European|American|Javanese|Bahasa|Microsoft|Google|Python|Excel|Office)$/.test(core) || /^(Indonesia|Nigeria|Pakistan|Malaysia|Africa|Asia|Europe)/.test(core));
      if (!first && !keep) out = w.toLowerCase();
      if (first && core) { out = w.replace(/\p{L}/u, (c) => c.toUpperCase()); }
      first = /[:?!.]$/.test(w);
      return out;
    }).join("");
  }

  return { COUNTRIES, countryOf, classifyLine, splitNames, isNameChunk, normDate, parseHistory, splitKeywords, extractMeta, pairPeople, parsePeopleText, apaName, apaAuthors, sentenceCase, cleanAbstractPara, words };
});
