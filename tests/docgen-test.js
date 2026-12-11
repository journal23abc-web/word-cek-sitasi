// node tests/docgen-test.js <dir berisi naskah uji>  — uji Templating (TplDocgen) untuk JEPSI
const fs = require("fs"), path = require("path"), assert = require("assert");
const JSZip = require(process.env.JSZIP || "/opt/node-tools/node_modules/jszip");
global.TplMath = require("../src/math.js");
const E = require("../src/engine.js"); global.TplEngine = E;
global.TplMeta = require("../src/meta.js");
const G = require("../src/docgen.js");
const dir = process.argv[2] || "/home/claude/j";
const sk = fs.readFileSync(path.join(__dirname, "../src", G.SKELETONS.jepsi));
const CASES = [
  { file: "m.docx", name: "003 Algorithmic", refs: 88, tables: 2, extras: ["ACKNOWLEDGMENTS", "CONFLICT OF INTEREST", "FUNDING"], missing: ["AUTHOR CONTRIBUTION STATEMENT", "AI DISCLOSURE STATEMENT"], minItems: { method: 20, rd: 90 }, authors: ["Umar Garba", "Philip Abayomi Olorunfemi"], affs: 2, email: "umargarba10@gmail.com", kw: 6, cite: "Garba, U., & Olorunfemi, P. A. (" },
  { file: "t.docx", name: "JEPSI 98–113 (contoh)", refs: 56, tables: 2, extras: [], missing: [], minItems: { method: 20, rd: 15 }, authors: ["Khalida Nasreen", "Tanimu Umar", "Muhammad Tanveer Afzal"], affs: 3, email: "nasreengul78@gmail.com", kw: 4, cite: "Nasreen, K., Umar, T., & Afzal, M. T. (" },
  { file: "b.docx", name: "Banik (JEPSI)", refs: 69, tables: 4, extras: [], missing: [], minItems: { method: 30, rd: 60 }, authors: ["Sunanda Banik", "Baidurya Roy"], affs: 1, email: "profkassim05@gmail.com", kw: 4, cite: "Banik, S., & Roy, B. (" },
];
let fail = 0;
(async () => {
  for (const c of CASES) {
    const f = path.join(dir, c.file);
    if (!fs.existsSync(f)) { console.log("lewati", c.name); continue; }
    try {
      const r = await G.generate({ source: fs.readFileSync(f), skeleton: sk, profile: E.presetFor("jepsi"), JSZip, base: "jepsi" });
      const rp = r.report;
      assert.strictEqual(rp.references, c.refs, "jumlah referensi");
      assert.strictEqual(rp.tables, c.tables, "jumlah tabel");
      assert.deepStrictEqual(rp.extras.map((x) => x.title), c.extras, "bagian tambahan");
      assert.deepStrictEqual(rp.missing, c.missing, "bagian berisi teks contoh");
      const it = Object.fromEntries(rp.sections.map((s) => [s.key, s.items]));
      for (const [k, n] of Object.entries(c.minItems)) assert.ok(it[k] >= n, `${k}: ${it[k]} item < ${n}`);
      const order = rp.outline.map((o) => o.title);
      assert.deepStrictEqual(order.slice(0, 4), ["INTRODUCTION", "METHOD", "RESULTS AND DISCUSSION", "CONCLUSION"]);
      assert.strictEqual(order[order.length - 1], "REFERENCES");
      const m = rp.meta;
      assert.deepStrictEqual(m.authors.map((a) => a.name), c.authors, "penulis");
      assert.strictEqual(m.affiliations.length, c.affs, "jumlah afiliasi");
      assert.strictEqual(m.email, c.email, "e-mail");
      assert.strictEqual(m.keywords.length, c.kw, "jumlah keywords");
      assert.ok(["title", "authors", "affiliations", "email", "abstract", "keywords"].every((k) => rp.front[k] === "naskah"), "halaman depan harus dari naskah: " + JSON.stringify(rp.front));
      const doc = await r.zip.file("word/document.xml").async("string");
      assert.ok(!/\{\{[A-Z]+\}\}/.test(doc), "penanda {{…}} masih ada");
      assert.ok(doc.replace(/<[^>]+>/g, "").replace(/&amp;/g, "&").includes(c.cite), "To cite tidak sesuai");
      assert.ok(!doc.includes("{{BODY}}"), "penanda {{BODY}} masih ada");
      if (c.file !== "t.docx") assert.ok(!/Nasreen|Taunsa|nasreengul/.test(doc), "data penulis contoh asli bocor");
      const rels = await r.zip.file("word/_rels/document.xml.rels").async("string");
      const ids = new Set([...rels.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]));
      for (const m of doc.matchAll(/r:(?:id|embed|link)="([^"]+)"/g)) assert.ok(ids.has(m[1]), "relasi hilang: " + m[1]);
      const dp = [...doc.matchAll(/<wp:docPr [^>]*id="(\d+)"/g)].map((m) => m[1]);
      assert.strictEqual(new Set(dp).size, dp.length, "id gambar (docPr) ganda");
      fs.writeFileSync(path.join(require("os").tmpdir(), "docgen-" + c.file), await r.zip.generateAsync({ type: "nodebuffer" }));
      console.log(`✓ ${c.name}: ${rp.outline.map((o) => o.title.split(" ")[0] + "=" + o.items).join(" ")}`);
    } catch (e) { fail++; console.log(`✗ ${c.name}: ${e.message}`); }
  }
  // IJOBER: naskah copyedit contoh (FIX1) dibuat ulang dari isinya sendiri + naskah lain
  const skI = fs.readFileSync(path.join(__dirname, "../src", G.SKELETONS.ijober));
  const IJ = [
    { file: process.env.IJ_FIX1 || "/home/claude/ij/fix1.docx", name: "IJOBER FIX1 (contoh)", refs: 43, tables: 7, figures: 1, links: 92,
      authors: ["Donny Arif Kurniawan", "Driana Leniwati"], affLine: "1,2Universitas Muhammadiyah Malang, Malang, Indonesia", dates: "(Received: 30.06.2026; Revised: 10.08.2026; Accepted: 20.08.2026)",
      heads: ["1.1 Hypothesis Development", "2.6 Qualitative Method", "3.5 Qualitative Findings", "3.6 Discussion"], notNumbered: ["Theme 1: Three-Lines-of-Defense Risk Governance (supports H1)"] },
    { file: process.env.IJ_V4 || "/home/claude/ij/v4.docx", name: "IJOBER v4 (Raspati et al.)", refs: 85, tables: 11, figures: 2, links: 271,
      authors: ["Galih Raspati", "Ce Gunawan", "Yuyun Yuniati"], affLine: "1Management Study Program, Faculty of Economics and Business, Universitas Sains Indonesia, Bekasi, West Java, Indonesia",
      heads: ["1.2 Direct Effects (H1–H6)", "3.1 Results", "3.2 Discussion"], notNumbered: ["Respondent Profile"] },
  ];
  for (const c of IJ) {
    if (!fs.existsSync(c.file)) { console.log("lewati", c.name); continue; }
    try {
      const r = await G.generate({ source: fs.readFileSync(c.file), skeleton: skI, profile: E.presetFor("ijober"), JSZip, base: "ijober" });
      const rp = r.report;
      assert.strictEqual(rp.references, c.refs, "jumlah referensi");
      assert.strictEqual(rp.tables, c.tables, "jumlah tabel");
      assert.strictEqual(rp.figures, c.figures, "jumlah gambar");
      assert.ok(rp.citations.links >= c.links, `tautan sitasi ${rp.citations.links} < ${c.links}`);
      assert.deepStrictEqual(rp.meta.authors.map((a) => a.name), c.authors, "penulis");
      const doc = await r.zip.file("word/document.xml").async("string");
      const paras = doc.split("</w:p>").map((x) => x.replace(/<[^>]+>/g, "").replace(/&amp;/g, "&").trim());
      assert.ok(paras.includes(c.affLine), "baris afiliasi IJOBER: " + c.affLine);
      if (c.dates) assert.ok(paras.includes(c.dates), "baris tanggal IJOBER");
      c.heads.forEach((h) => assert.ok(paras.includes(h), "sub-heading bernomor: " + h));
      c.notNumbered.forEach((h) => assert.ok(paras.includes(h), "sub-heading tanpa nomor: " + h));
      assert.ok(!/\{\{[A-Z]+\}\}/.test(doc), "penanda {{…}} masih ada");
      const bms = [...doc.matchAll(/<w:bookmarkStart [^>]*w:name="([^"]+)"/g)].map((m) => m[1]);
      assert.strictEqual(new Set(bms).size, bms.length, "bookmark ganda");
      [...doc.matchAll(/w:anchor="([^"]+)"/g)].forEach((m) => assert.ok(bms.includes(m[1]), "tautan tanpa bookmark: " + m[1]));
      console.log(`✓ ${c.name}: ${rp.outline.map((o) => o.title.split(" ").slice(0, 2).join(" ") + "=" + o.items).join(" ")} | tautan ${rp.citations.links}`);
    } catch (e) { fail++; console.log(`✗ ${c.name}: ${e.message}`); }
  }
  // jurnal tambahan dari file contoh (TplSkeleton): STDS (tata letak JEPSI) + contoh JEPSI/IJOBER sendiri
  global.TplDocgen = G;
  const S = require("../src/skeleton.js");
  const SK = [
    { file: process.env.STDS || "/home/claude/fam/c.docx", layout: "jepsi", name: "STDS (contoh baru)", journal: "Social Transformation, Data and Society", abbrev: "STDS", doi: "10.66053/stds",
      concl: "CONCLUSIONS", date: "January, 14 2026", leak: /Eyong|akorolly|Bamenda/ },
    { file: path.join(dir, "t.docx"), layout: "jepsi", name: "JEPSI lewat file contoh", journal: "Journal of Education Psychology and Social Development", abbrev: "JEPSI", concl: "CONCLUSION", leak: /Nasreen|nasreengul|Taunsa/ },
    { file: process.env.IJ_FIX1 || "/home/claude/ij/fix1.docx", layout: "ijober", name: "IJOBER lewat file contoh", abbrev: "IJOBER", concl: "4. CONCLUSIONS AND SUGGESTION", leak: /donnyarvisu|Leniwati/ },
  ];
  for (const c of SK) {
    if (!fs.existsSync(c.file)) { console.log("lewati", c.name); continue; }
    try {
      assert.strictEqual(await S.guessLayout(fs.readFileSync(c.file), JSZip), c.layout, "tebakan tata letak");
      const b = await S.build({ sample: fs.readFileSync(c.file), layout: c.layout, JSZip });
      b.info.id = "t";
      if (c.journal) assert.strictEqual(b.info.journalName, c.journal, "nama jurnal");
      assert.strictEqual(b.info.abbrev, c.abbrev, "singkatan");
      if (c.doi) assert.strictEqual(b.info.doiPrefix, c.doi, "awalan DOI");
      const sk = await b.zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
      assert.ok(sk.length < 600 * 1024, "kerangka terlalu besar: " + sk.length);
      const prof = S.makeProfile(E.presetFor(c.layout), b.info, c.abbrev);
      const r = await G.generate({ source: fs.readFileSync(path.join(dir, "m.docx")), skeleton: sk, profile: prof, JSZip, base: c.layout, journalInfo: S.journalInfoOf(prof) });
      const all = await Promise.all(Object.keys(r.zip.files).filter((n) => /\.(xml|rels)$/.test(n)).map((n) => r.zip.file(n).async("string")));
      assert.ok(!all.some((x) => c.leak.test(x)), "data penulis contoh terbawa");
      const doc = all[Object.keys(r.zip.files).filter((n) => /\.(xml|rels)$/.test(n)).indexOf("word/document.xml")];
      const paras = doc.split("</w:p>").map((x) => x.replace(/<[^>]+>/g, "").replace(/&amp;/g, "&").trim());
      assert.ok(paras.includes(c.concl), "judul bagian dari contoh: " + c.concl);
      if (c.date) assert.ok(paras.some((x) => x.endsWith(c.date)), "format tanggal contoh");
      if (c.journal && c.layout === "jepsi") assert.ok(paras.some((x) => x.startsWith("To cite") && x.includes(c.journal) && (!c.doi || x.includes(c.doi))), "To cite memakai nama jurnal & DOI contoh");
      assert.strictEqual(r.report.references, 88, "referensi 003");
      console.log(`✓ ${c.name}: ${b.info.abbrev}, ${Math.round(sk.length / 1024)} KB, bagian: ${b.info.sections.map((x) => x.title).join(" | ")}`);
    } catch (e) { fail++; console.log(`✗ ${c.name}: ${e.message}`); }
  }
  try {
    const f = path.join(dir, "m.docx");
    const r = await G.generate({ source: fs.readFileSync(f), skeleton: sk, profile: E.presetFor("jepsi"), JSZip, base: "jepsi", meta: {}, manualSections: { ai: "We used no AI tools." } });
    assert.ok(Object.values(r.report.front).every((v) => v === "contoh"), "meta kosong harus memakai data contoh");
    const doc = (await r.zip.file("word/document.xml").async("string")).replace(/<[^>]+>/g, "");
    assert.ok(doc.includes("Amelia R. Hartono") && doc.includes("We used no AI tools."), "data contoh / isian manual tidak masuk");
    assert.deepStrictEqual(r.report.missing, ["AUTHOR CONTRIBUTION STATEMENT"]);
    const TM = global.TplMeta;
    const pp = TM.parsePeopleText("Ahmad Fauzi¹, Siti Rahma²*\n¹Universitas Negeri Makassar, Makassar, Indonesia\n²Kyoto University, Japan\nsiti.rahma@unm.ac.id");
    assert.deepStrictEqual(pp.authors.map((a) => [a.name, a.aff.join(",")]), [["Ahmad Fauzi", "1"], ["Siti Rahma", "2"]]);
    assert.strictEqual(pp.email, "siti.rahma@unm.ac.id");
    console.log("✓ data contoh, isian manual, dan pemisah penulis/instansi");
  } catch (e) { fail++; console.log("✗ data contoh / isian manual:", e.message); }
  process.exit(fail ? 1 : 0);
})();
