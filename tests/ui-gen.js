// node tests/ui-gen.js <naskah.docx> <out.docx> [screenshot.png]
// Uji tab Templating di Chromium dengan Word tiruan: naskah = "dokumen yang sedang terbuka" (Office File API tiruan)
const { chromium } = require("playwright");
const http = require("http"), fs = require("fs"), path = require("path");
const root = path.join(__dirname, "../src");
const [src, out, shot, journal] = process.argv.slice(2);
const srv = http.createServer((req, res) => {
  const f = path.join(root, decodeURIComponent(req.url.split("?")[0]));
  if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end(); }
  const ct = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css" }[path.extname(f)] || "application/octet-stream";
  res.writeHead(200, { "Content-Type": ct }); fs.createReadStream(f).pipe(res);
}).listen(0, async () => {
  const port = srv.address().port;
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 360, height: 1800 } });
  const errs = [];
  page.on("pageerror", (e) => errs.push(e.message));
  await page.route(/appsforoffice|license\.js/, (r) => r.fulfill({ status: 200, body: "", contentType: "text/javascript" }));
  const b64 = fs.readFileSync(src).toString("base64");
  await page.addInitScript(({ b64, name }) => {
    const bin = atob(b64), bytes = Array.from(bin, (c) => c.charCodeAt(0));
    const S = 300000, n = Math.ceil(bytes.length / S);
    window.Office = {
      HostType: { Word: "Word" }, FileType: { Compressed: "compressed" }, AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
      onReady(cb) { setTimeout(() => cb({ host: "Word" }), 20); },
      context: { document: { url: "C:\\\\Naskah\\\\" + name, getFileAsync(t, o, cb) {
        cb({ status: "succeeded", value: { sliceCount: n, getSliceAsync(i, cb2) { setTimeout(() => cb2({ status: "succeeded", value: { data: bytes.slice(i * S, (i + 1) * S) } }), 5); }, closeAsync() {} } });
      } } },
    };
    window.Word = { run: async (fn) => fn({ sync: async () => {}, application: { createDocument(b) { return { open() { window.__opened = b; } }; } },
      document: { body: { paragraphs: { load() { return this; }, items: [] }, getOoxml() { return { value: "" }; } } } }) };
  }, { b64, name: path.basename(src) });
  await page.goto(`http://localhost:${port}/taskpane.html`);
  await page.waitForFunction(() => window.__tplGen && document.querySelector("#genJournal").options.length > 0);
  await page.click('.tab[data-tab="gen"]');
  await page.waitForSelector('.gitem[data-k="title"]', { timeout: 30000 });
  if (journal) { await page.selectOption("#genJournal", journal); await page.waitForTimeout(300); await page.waitForSelector('.gitem[data-k="title"]', { timeout: 30000 }); }
  console.log("jurnal:", await page.$eval("#genJournal", (s) => s.value), "| pilihan:", JSON.stringify(await page.$$eval("#genJournal option", (o) => o.map((x) => x.value + (x.disabled ? "(segera)" : "")))));
  const chips = await page.$$eval(".gitem .ghead", (h) => h.map((x) => x.textContent.replace(/\s+/g, " ").trim()));
  console.log("hasil cek:\n  " + chips.join("\n  "));
  console.log("ringkasan:", await page.textContent(".gsum"));
  // isi manual satu bagian yang tidak ada
  const ta = await page.$('.sec-item[data-key="contrib"] .s-text');
  if (ta) { await ta.fill("Umar Garba: Conceptualization, Writing – original draft. Philip Abayomi Olorunfemi: Supervision, Writing – review & editing."); }
  if (ta) console.log("contrib setelah diisi:", await page.textContent('.sec-item[data-key="contrib"] .gchip'));
  if (shot) await page.screenshot({ path: shot, fullPage: true });
  await page.click("#genRun");
  await page.waitForFunction(() => window.__opened, null, { timeout: 60000 });
  fs.writeFileSync(out, Buffer.from(await page.evaluate(() => window.__opened), "base64"));
  console.log("dokumen dibuka:", fs.statSync(out).size, "byte");
  console.log("laporan:", (await page.textContent("#genResult .hint")).trim());
  const cs = await page.$("#genResult details .gchip"); if (cs) console.log("tautan:", await cs.textContent());
  // tempel daftar penulis & instansi → dipisah otomatis
  await page.click(".gpaste summary");
  await page.fill("#gPeople", "Ahmad Fauzi¹, Siti Rahma²*\n¹Universitas Negeri Makassar, Makassar, Indonesia\n²Kyoto University, Japan");
  await page.click("#gParse");
  const rows = await page.$$eval("#gAuthors .arow", (r) => r.map((x) => x.querySelector(".a-name").value + " [" + x.querySelector(".a-aff").value + "]" + (x.querySelector(".a-cor input").checked ? "*" : "")));
  const affs = await page.$$eval("#gAffs .f-text", (r) => r.map((x) => x.value));
  console.log("tempel penulis:", rows.join(", "), "|", affs.join(" / "), "|", await page.textContent('.gitem[data-k="people"] .gchip'));
  console.log("error halaman:", errs.length ? errs : "tidak ada");
  await browser.close(); srv.close();
});
