/*
 * TplSkeleton — membuat kerangka template Templating dari SATU naskah copyedit jurnal (file .docx).
 * Dipakai untuk jurnal yang tata letaknya sama dengan template yang sudah ada (mis. keluarga JEPSI)
 * tetapi berbeda header/footer, logo, nama jurnal, DOI, atau judul bagian.
 *
 *  build({ sample, layout: "jepsi" | "ijober", JSZip }) →
 *    { zip, info: { journalName, abbrev, doiPrefix, issue, sections: [{ title, key }], layout, warnings: [] } }
 *
 * Halaman depan diganti penanda {{TITLE}}, {{AUTHORS}}, {{AFF}}, {{EMAIL}}, {{KW}}/{{KWLINE}}, {{ABSTRACT}},
 * {{RECEIVED}}, {{REVISED}}, {{ACCEPTED}}, {{CITE}}; isi artikel diganti {{BODY}}. Data penulis contoh dibuang
 * (catatan kaki, komentar, properti file, ekstensi web pihak ketiga), font tersemat dibuang supaya ringan.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.TplSkeleton = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const DG = () => (typeof TplDocgen !== "undefined" ? TplDocgen : (typeof self !== "undefined" && self.TplDocgen) || (typeof require === "function" ? require("./docgen.js") : null));

  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const ZW = /[\u200b-\u200d\ufeff]/g;
  const EMAIL = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/;

  function kids(n, name) { return n && n.children ? n.children.filter((c) => c.name && (!name || c.name === name)) : []; }
  function kid(n, name) { return n && n.children ? n.children.find((c) => c.name === name) : null; }
  function* walk(n) { if (!n || !n.children) return; for (const c of n.children) { if (c.name) { yield c; yield* walk(c); } } }
  const textOf = (n) => (n.text != null ? n.text : (n.children || []).map(textOf).join(""));
  const raw = (src, n) => src.slice(n.s, n.e);

  /** paragraf: teks, run bertulisan (dengan rPr mentah) */
  function pInfo(src, p) {
    const runs = [];
    for (const r of walk(p)) {
      if (r.name !== "w:r") continue;
      const t = [...walk(r)].filter((x) => x.name === "w:t").map(textOf).join("");
      if (!t) continue;
      const rp = kid(r, "w:rPr");
      const rpr = rp ? raw(src, rp) : "";
      runs.push({ text: t, rpr, sup: /<w:vertAlign w:val="superscript"/.test(rpr), b: /<w:b\/>|<w:b w:val="(1|true|on)"\/>/.test(rpr), i: /<w:i\/>|<w:i w:val="(1|true|on)"\/>/.test(rpr) });
    }
    const ppr = kid(p, "w:pPr");
    const style = ppr && kid(ppr, "w:pStyle") ? kid(ppr, "w:pStyle").attrs["w:val"] : "";
    return { node: p, text: runs.map((r) => r.text).join("").replace(ZW, "").trim(), runs, pPr: ppr ? raw(src, ppr) : "", style, jc: ppr && kid(ppr, "w:jc") ? kid(ppr, "w:jc").attrs["w:val"] : "" };
  }
  const run = (text, rpr) => `<w:r>${rpr || ""}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
  const para = (pi, parts) => `<w:p>${pi.pPr}${parts.map(([t, rpr]) => run(t, rpr)).join("")}</w:p>`;
  const rprOf = (pi, pred) => { const r = pi.runs.find((x) => x.text.trim() && pred(x)); return r ? r.rpr : (pi.runs[0] ? pi.runs[0].rpr : ""); };
  const noBold = (rpr) => rpr.replace(/<w:bCs?(?: w:val="[^"]*")?\/>/g, "");
  const withItalic = (rpr) => (/<w:i\/>/.test(rpr) ? rpr : rpr.replace(/(<w:rPr>(?:<w:rStyle[^>]*\/>)?(?:<w:rFonts[^>]*\/>)?(?:<w:bCs?(?: w:val="[^"]*")?\/>)*)/, "$1<w:i/>").replace(/^$/, "<w:rPr><w:i/></w:rPr>"));

  const isSectionTitle = (pi, layout) => {
    const t = pi.text;
    if (!t || t.length > 90) return false;
    if (layout === "ijober") return /^Heading1$/i.test(pi.style) || /^\d+\.\s+[A-Z][A-Z ,&-]+$/.test(t) || /^REFERENCES?$/.test(t);
    const letters = t.replace(/[^\p{L}]/gu, "");
    const vis = pi.runs.filter((r) => r.text.trim());
    return letters.length >= 4 && letters === letters.toUpperCase() && vis.length > 0 && vis.every((r) => r.b);
  };

  /** pola tanggal di contoh: "August, 04 2026" → "M, DD YYYY"; "August 4, 2026" → "M D, YYYY"; "30.06.2026" → "DD.MM.YYYY" */
  function dateFormatOf(t) {
    if (/^[A-Za-z]+,\s*\d{1,2}\s+\d{4}$/.test(t)) return /,\s*0\d/.test(t) ? "M, DD YYYY" : "M, D YYYY";
    if (/^[A-Za-z]+\s+\d{1,2},\s*\d{4}$/.test(t)) return "M D, YYYY";
    if (/^\d{1,2}\.\d{1,2}\.\d{4}$/.test(t)) return "DD.MM.YYYY";
    if (/^\d{1,2}\s+[A-Za-z]+\s+\d{4}$/.test(t)) return "D M YYYY";
    return "";
  }

  async function build(opts) {
    const JSZip = opts.JSZip || (typeof self !== "undefined" && self.JSZip) || (typeof require === "function" ? require("jszip") : null);
    const layout = opts.layout === "ijober" ? "ijober" : "jepsi";
    const D = DG();
    const zin = opts.sample instanceof JSZip ? opts.sample : await JSZip.loadAsync(opts.sample);
    const docFile = zin.file("word/document.xml");
    if (!docFile) throw new Error("File contoh bukan dokumen Word (.docx) yang valid.");
    let src = await docFile.async("string");
    const root = D.parseXml(src);
    const body = [...walk(root)].find((n) => n.name === "w:body");
    if (!body) throw new Error("Isi dokumen contoh tidak terbaca.");
    const top = kids(body);
    const warnings = [];

    // ---------- 1) awal isi artikel & daftar judul bagian ----------
    const startIdx = top.findIndex((n) => n.name === "w:p" && /^(\d+\.\s*)?INTRODUCTION$/i.test(pInfo(src, n).text));
    if (startIdx < 0) throw new Error("Judul INTRODUCTION tidak ditemukan di file contoh. Pastikan file ini naskah copyedit jurnal tersebut.");
    const sectPr = top[top.length - 1] && top[top.length - 1].name === "w:sectPr" ? top[top.length - 1] : null;
    const sections = [];
    top.slice(startIdx).forEach((n) => {
      if (n.name !== "w:p") return;
      const pi = pInfo(src, n);
      if (!isSectionTitle(pi, layout)) return;
      const hk = D.headingKey(pi.text);
      sections.push({ title: pi.text, key: hk.key });
    });

    // ---------- 2) halaman depan → penanda ----------
    const edits = []; // {s, e, x}
    const replaceNode = (n, x) => edits.push({ s: n.s, e: n.e, x });
    const front = top.slice(0, startIdx);
    const fps = front.filter((n) => n.name === "w:p").map((n) => pInfo(src, n));
    const info = { layout, journalName: "", abbrev: "", doiPrefix: "", issue: "", sections, warnings };

    const titleP = fps.find((p) => p.text.length > 10);
    if (!titleP) throw new Error("Judul artikel di halaman depan contoh tidak ditemukan.");
    replaceNode(titleP.node, para(titleP, [["{{TITLE}}", rprOf(titleP, () => true)]]));
    const after = fps.slice(fps.indexOf(titleP) + 1).filter((p) => p.text);

    if (layout === "jepsi") {
      // penulis = baris pertama setelah judul; afiliasi = baris sampai "Corresponding …"; tabel ARTICLE INFO/ABSTRACT
      let i = 0, affDone = false;
      if (after[i] && !/correspond|e-?mail/i.test(after[i].text)) { replaceNode(after[i].node, para(after[i], [["{{AUTHORS}}", rprOf(after[i], (r) => !r.sup)]])); i++; }
      else warnings.push("Baris penulis tidak ditemukan.");
      for (; i < after.length; i++) {
        const p = after[i];
        if (/correspond|e-?mail/i.test(p.text)) {
          const label = (p.text.split(EMAIL)[0] || "Corresponding e-mail: ").replace(/\s*$/, " ");
          replaceNode(p.node, para(p, [[label, rprOf(p, (r) => !EMAIL.test(r.text))], ["{{EMAIL}}", rprOf(p, (r) => EMAIL.test(r.text))]]));
          break;
        }
        if (!affDone) { replaceNode(p.node, para(p, [["{{AFF}}", rprOf(p, (r) => !r.sup)]])); affDone = true; }
        else replaceNode(p.node, "");
      }
      const tbl = front.find((n) => n.name === "w:tbl");
      if (!tbl) throw new Error("Tabel ARTICLE INFO / ABSTRACT tidak ditemukan; mungkin tata letaknya seperti IJOBER.");
      let inKw = false, inHist = false, kwDone = false, absDone = false;
      for (const n of walk(tbl)) {
        if (n.name !== "w:p") continue;
        const p = pInfo(src, n), t = p.text;
        if (!t) continue;
        if (/^Keywords?\b/i.test(t)) { inKw = true; inHist = false; const rest = t.replace(/^Keywords?\s*:?\s*/i, ""); if (rest) { replaceNode(n, para(p, [[t.slice(0, t.length - rest.length), rprOf(p, (r) => r.b)], ["{{KW}}", rprOf(p, (r) => !r.b)]])); kwDone = true; } continue; }
        if (/^Article History/i.test(t)) { inHist = true; inKw = false; continue; }
        if (/^(ARTICLE INFO|ABSTRACT)$/i.test(t) || /open access/i.test(t)) { inKw = inHist = false; continue; }
        if (/^To cite this article/i.test(t)) {
          // nama jurnal = bagian miring; DOI = awalan doi
          const itRaw = p.runs.filter((r) => r.i && !/to cite/i.test(r.text)).map((r) => r.text).join("").trim().replace(/[,.\s]+$/, "");
          info.citeVolumeItalic = /,\s*\d+$/.test(itRaw); // "Journal Name, 1" miring → volume ikut miring (APA 7)
          const it = itRaw.replace(/[,\s]+\d+(\s*\(\d+\))?$/, "");
          if (it) info.journalName = it;
          const doi = /doi\.org\/(10\.\d{4,9}\/[A-Za-z]+)/i.exec(t);
          if (doi) info.doiPrefix = doi[1];
          const iss = /,\s*(\d+)\((\d+)\)/.exec(t);
          if (iss) info.issue = `Vol. ${iss[1]} No. ${iss[2]}`;
          const lab = rprOf(p, (r) => r.b), val = noBold(rprOf(p, (r) => !r.b && !r.i));
          replaceNode(n, para(p, [["To cite this article", lab], [": ", val], ["{{CITE}}", val]]));
          inKw = inHist = false;
          continue;
        }
        if (t.length > 200 && !absDone) { replaceNode(n, para(p, [["{{ABSTRACT}}", rprOf(p, () => true)]])); absDone = true; inKw = inHist = false; continue; }
        if (t.length > 200) { replaceNode(n, ""); continue; }
        if (inKw) { if (!kwDone) { replaceNode(n, para(p, [["{{KW}}", rprOf(p, () => true)]])); kwDone = true; } else replaceNode(n, ""); continue; }
        if (inHist) {
          const m = /^(Received|Revised|Accepted|Published|Available online)\s*:/i.exec(t);
          if (m && !info.dateFormat) info.dateFormat = dateFormatOf(t.slice(m[0].length).trim());
          if (m) { const lab = m[1][0].toUpperCase() + m[1].slice(1).toLowerCase(); replaceNode(n, para(p, [[lab + ": ", rprOf(p, () => true)], ["{{" + lab.toUpperCase().split(" ")[0] + "}}", rprOf(p, () => true)]])); }
        }
      }
      if (!absDone) warnings.push("Paragraf abstrak di contoh tidak ditemukan.");
      if (!kwDone) warnings.push("Keywords di contoh tidak ditemukan.");
    } else {
      // IJOBER: judul, penulis, afiliasi, *e-mail, (Received …), ABSTRACT, abstrak, Keywords
      let authorsDone = false, affDone = false;
      for (const p of after) {
        const t = p.text;
        if (t === "ABSTRACT") continue;
        if (/^\*?\s*e-?mail/i.test(t)) { replaceNode(p.node, para(p, [["*e-mail: ", rprOf(p, (r) => !EMAIL.test(r.text))], ["{{EMAIL}}", rprOf(p, (r) => EMAIL.test(r.text))]])); continue; }
        if (/^\(Received/i.test(t)) {
          const dm = /Received\s*:\s*([^;)]+)/i.exec(t); if (dm) info.dateFormat = dateFormatOf(dm[1].trim());
          const lab = rprOf(p, (r) => r.b), val = rprOf(p, (r) => !r.b);
          replaceNode(p.node, para(p, [["(", val], ["Received", lab], [": ", val], ["{{RECEIVED}}", val], ["; ", val], ["Revised", lab], [": ", val], ["{{REVISED}}", val], ["; ", val], ["Accepted", lab], [": ", val], ["{{ACCEPTED}}", val], [")", val]]));
          continue;
        }
        if (/^Keywords?\b/i.test(t)) { replaceNode(p.node, para(p, [["Keywords", rprOf(p, (r) => r.b)], [": ", rprOf(p, (r) => !r.b)], ["{{KWLINE}}", rprOf(p, (r) => !r.b)]])); continue; }
        if (t.length > 200) { replaceNode(p.node, para(p, [["{{ABSTRACT}}", rprOf(p, () => true)]])); continue; }
        if (!authorsDone) { replaceNode(p.node, para(p, [["{{AUTHORS}}", rprOf(p, (r) => !r.sup)]])); authorsDone = true; continue; }
        if (!affDone) { replaceNode(p.node, para(p, [["{{AFF}}", rprOf(p, (r) => !r.sup)]])); affDone = true; continue; }
        if (affDone && !/^\(|^ABSTRACT/.test(t)) replaceNode(p.node, ""); // afiliasi berikutnya: digandakan add-in
      }
    }

    // ---------- 3) isi artikel → {{BODY}} ----------
    const bodyStart = top[startIdx].s, bodyEnd = sectPr ? sectPr.s : body.e - "</w:body>".length;
    edits.push({ s: bodyStart, e: bodyEnd, x: "<w:p><w:r><w:t>{{BODY}}</w:t></w:r></w:p>" });
    edits.sort((a, b) => b.s - a.s);
    edits.forEach((ed) => { src = src.slice(0, ed.s) + ed.x + src.slice(ed.e); });
    src = src.replace(/(<w:pgNumType\b[^>]*w:start=")\d+(")/g, "$11$2");

    // ---------- 4) info jurnal dari header ----------
    let headerText = "";
    for (const n of Object.keys(zin.files).filter((f) => /^word\/header\d*\.xml$/.test(f))) headerText += " " + (await zin.file(n).async("string")).replace(/<[^>]+>/g, " ");
    headerText = headerText.replace(/\s+/g, " ");
    const url = /index\.php\/([A-Za-z]+)/.exec(headerText);
    info.abbrev = (url && url[1].toUpperCase()) || (info.doiPrefix.split("/")[1] || "").toUpperCase();
    if (!info.issue) { const v = /Vol\.?\s*(\d+)\s*,?\s*No\.?\s*(\d+)/i.exec(headerText); if (v) info.issue = `Vol. ${v[1]} No. ${v[2]}`; }
    if (!info.journalName) {
      // nama jurnal: teks header terpanjang yang bukan ISSN/URL/Vol
      const cand = headerText.split(/\s{2,}|E-ISSN|P-ISSN|ISSN|https?:\/\/\S+|Vol\.|PAGE|\d{4}-\d{3}[\dXx]|\|/).map((x) => x.trim().replace(/^[,.\s]+|[,.\s]+$/g, ""))
        .filter((x) => /[A-Za-z]{4}/.test(x) && x.split(" ").length >= 3 && !/\d/.test(x) && !/^(Page|No\.)/i.test(x));
      info.journalName = cand.sort((a, b) => b.length - a.length)[0] || info.abbrev;
    }
    if (!sections.some((s) => s.key === "refs")) warnings.push("Judul REFERENCES tidak ditemukan di contoh.");

    // ---------- 5) bersihkan paket ----------
    const out = new JSZip();
    const names = Object.keys(zin.files).filter((n) => !zin.files[n].dir);
    const used = new Set([...src.matchAll(/r:(?:id|embed|link|pict)="([^"]+)"/g)].map((m) => m[1]));
    let rels = zin.file("word/_rels/document.xml.rels") ? await zin.file("word/_rels/document.xml.rels").async("string") : "";
    rels = rels.replace(/<Relationship\b[^>]*\/>/g, (rel) => {
      const id = (/Id="([^"]+)"/.exec(rel) || [])[1];
      if (/\/(hyperlink|image|comments|commentsExtended|commentsIds|people|commentsExtensible)"/.test(rel) && !used.has(id)) return "";
      return rel;
    });
    const usedMedia = new Set();
    for (const n of names.filter((f) => f.endsWith(".rels"))) {
      const x = n === "word/_rels/document.xml.rels" ? rels : await zin.file(n).async("string");
      for (const m of x.matchAll(/Target="(?:\.\.\/)?(?:word\/)?(media\/[^"]+)"/g)) usedMedia.add("word/" + m[1]);
    }
    const drop = (n) => /^word\/(fonts|webextensions)\//.test(n) || n === "word/_rels/fontTable.xml.rels" || /^word\/(comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml$/.test(n)
      || (/^word\/media\//.test(n) && !usedMedia.has(n));
    for (const n of names) {
      if (drop(n)) continue;
      let data;
      if (n === "word/document.xml") data = src;
      else if (n === "word/_rels/document.xml.rels") data = rels;
      else if (/\.(xml|rels)$/.test(n)) {
        data = await zin.file(n).async("string");
        if (n === "word/fontTable.xml") data = data.replace(/<w:embed(?:Regular|Bold|Italic|BoldItalic)\b[^>]*\/>/g, "");
        if (n === "word/settings.xml") data = data.replace(/<w:(?:embedTrueTypeFonts|embedSystemFonts|saveSubsetFonts)\b[^>]*\/>/g, "").replace(/<w:rsids>[\s\S]*?<\/w:rsids>/, "");
        if (n === "_rels/.rels") data = data.replace(/<Relationship\b[^>]*webextension[^>]*\/>/g, "");
        if (n === "[Content_Types].xml") data = data.replace(/<Override\b[^>]*PartName="\/word\/(?:webextensions|fonts)\/[^"]*"[^>]*\/>/g, "").replace(/<Override\b[^>]*PartName="\/word\/(?:comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml"[^>]*\/>/g, "").replace(/<Default Extension="odttf"[^>]*\/>/g, "");
        if (n === "docProps/core.xml") data = data.replace(/<(dc:creator|cp:lastModifiedBy|dc:title|dc:subject|cp:keywords|dc:description)>[^<]*<\/\1>/g, "<$1></$1>");
        if (n === "docProps/app.xml") data = data.replace(/<(Company|Manager)>[^<]*<\/\1>/g, "<$1></$1>");
        // catatan kaki/akhir milik isi artikel contoh: sisakan pemisah saja
        if (n === "word/footnotes.xml" || n === "word/endnotes.xml") data = data.replace(/<w:(footnote|endnote)\b(?![^>]*w:type="(?:separator|continuationSeparator|continuationNotice)")[^>]*>[\s\S]*?<\/w:\1>/g, "");
      } else data = await zin.file(n).async("uint8array");
      out.file(n, data);
    }
    Object.keys(out.files).forEach((k) => { if (out.files[k].dir) delete out.files[k]; }); // entri folder mengganggu OneDrive/SharePoint
    return { zip: out, info };
  }

  /** tebak tata letak dari isi contoh: tabel ARTICLE INFO → JEPSI; "1. INTRODUCTION" bernomor → IJOBER */
  async function guessLayout(sample, JSZip) {
    JSZip = JSZip || (typeof self !== "undefined" && self.JSZip);
    const z = sample instanceof JSZip ? sample : await JSZip.loadAsync(sample);
    const f = z.file("word/document.xml");
    if (!f) return "";
    const t = (await f.async("string")).replace(/<\/w:p>/g, "\n").replace(/<[^>]+>/g, "");
    if (/^\s*ARTICLE INFO\s*$/m.test(t)) return "jepsi";
    if (/^\s*1\.\s*INTRODUCTION\s*$/m.test(t)) return "ijober";
    return "";
  }

  /** profil untuk jurnal baru: salinan profil tata letak dasar + nama jurnal + judul bagian dari contoh */
  function makeProfile(baseProfile, info, name) {
    const p = JSON.parse(JSON.stringify(baseProfile));
    p.name = name;
    p.journal = Object.assign({}, p.journal, { name: info.journalName, abbrev: info.abbrev });
    const found = info.sections.filter((s) => s.key);
    if (found.length >= 3) {
      p.sections = p.sections.filter((s) => s.kind === "abstract" || found.some((f) => f.key === s.key)).map((s) => {
        const f = found.find((x) => x.key === s.key);
        return f ? Object.assign({}, s, { title: f.title }) : s;
      });
    }
    p.custom = { id: info.id, layout: info.layout, doiPrefix: info.doiPrefix, dateFormat: info.dateFormat || "", citeVolumeItalic: !!info.citeVolumeItalic };
    return p;
  }

  /** info tambahan untuk TplDocgen.generate({ journalInfo }) dari profil jurnal tambahan */
  const journalInfoOf = (profile) => (profile && profile.custom ? { doiPrefix: profile.custom.doiPrefix, dateFormat: profile.custom.dateFormat || undefined, citeVolumeItalic: profile.custom.citeVolumeItalic } : {});

  return { build, makeProfile, journalInfoOf, dateFormatOf, guessLayout };
});
