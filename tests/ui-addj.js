// node tests/ui-addj.js <naskah.docx> <contoh-jurnal.docx> <out.docx> [screenshot.png]
// Uji "Tambah jurnal dari file contoh": Word tiruan dengan naskah terbuka, tambah jurnal, buat dokumen, muat ulang add-in, buat lagi.
const { chromium } = require("playwright");
const http = require("http"), fs = require("fs"), path = require("path"), JSZip = require("/opt/node-tools/node_modules/jszip");
const root = path.join(__dirname, "../src");
const [src, sample, out, shot] = process.argv.slice(2);
const srv = http.createServer((req, res) => {
  const f = path.join(root, decodeURIComponent(req.url.split("?")[0]));
  if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end(); }
  const ct = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css" }[path.extname(f)] || "application/octet-stream";
  res.writeHead(200, { "Content-Type": ct }); fs.createReadStream(f).pipe(res);
}).listen(0, async () => {
  const port = srv.address().port;
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ viewport: { width: 360, height: 1500 } });
  const page = await ctx.newPage();
  const errs = [];
  page.on("pageerror", (e) => errs.push(e.message));
  await page.route(/appsforoffice|license\.js/, (r) => r.fulfill({ status: 200, body: "", contentType: "text/javascript" }));
  const b64 = fs.readFileSync(src).toString("base64");
  await ctx.addInitScript(({ b64, name }) => {
    const bin = atob(b64), bytes = Array.from(bin, (c) => c.charCodeAt(0));
    window.Office = { HostType: { Word: "Word" }, FileType: { Compressed: "compressed" }, AsyncResultStatus: { Succeeded: "succeeded" },
      onReady(cb) { setTimeout(() => cb({ host: "Word" }), 20); },
      context: { document: { url: "C:\\\\Naskah\\\\" + name, getFileAsync(t, o, cb) { cb({ status: "succeeded", value: { sliceCount: 1, getSliceAsync(i, cb2) { cb2({ status: "succeeded", value: { data: bytes } }); }, closeAsync() {} } }); } } } };
    window.Word = { run: async (fn) => fn({ sync: async () => {}, application: { createDocument(b) { return { open() { window.__opened = b; } }; } }, document: { body: { paragraphs: { load() { return this; }, items: [] }, getOoxml() { return { value: "" }; } } } }) };
  }, { b64, name: path.basename(src) });
  const check = async (label) => {
    await page.waitForFunction(() => window.__opened, null, { timeout: 60000 });
    const buf = Buffer.from(await page.evaluate(() => window.__opened), "base64");
    const z = await JSZip.loadAsync(buf);
    const doc = (await z.file("word/document.xml").async("string")).replace(/<\/w:p>/g, "\n").replace(/<[^>]+>/g, "");
    let hdr = ""; for (const n of Object.keys(z.files).filter((f) => /header\d*\.xml$/.test(f))) hdr += (await z.file(n).async("string")).replace(/<[^>]+>/g, " ");
    const cite = (doc.match(/To cite this article.*$/m) || [""])[0];
    console.log(`${label}: ${buf.length} byte | header STDS: ${/Social Transformation/.test(hdr)} | judul CONCLUSIONS: ${/^CONCLUSIONS$/m.test(doc)} | To cite: ${cite.slice(-150)}`);
    await page.evaluate(() => { window.__opened = null; });
    return buf;
  };
  await page.goto(`http://localhost:${port}/taskpane.html`);
  await page.waitForFunction(() => window.__tplGen && document.querySelector("#genJournal").options.length > 0);
  await page.click('.tab[data-tab="gen"]');
  await page.waitForSelector('.gitem[data-k="title"]', { timeout: 30000 });
  await page.click("#ajBox summary");
  await page.setInputFiles("#ajFile", sample);
  await page.waitForSelector("#ajSave", { timeout: 30000 });
  console.log("terbaca:", JSON.stringify({ layout: await page.$eval("#ajLayout", (s) => s.value), nama: await page.$eval("#ajName", (i) => i.value), singkatan: await page.$eval("#ajAbbrev", (i) => i.value), doi: await page.$eval("#ajDoi", (i) => i.value).catch(() => "-"), bagian: await page.$$eval(".ajchips .gchip", (c) => c.map((x) => x.textContent)) }));
  if (shot) await page.screenshot({ path: shot.replace(/\.png$/, "_baca.png"), fullPage: true });
  await page.click("#ajSave");
  await page.waitForTimeout(500);
  console.log("pilihan template:", await page.$eval("#genJournal", (s) => s.options[s.selectedIndex].text), "| daftar:", (await page.textContent("#genCustomList")).replace(/\s+/g, " ").slice(0, 120));
  await page.waitForSelector('.gitem[data-k="title"]', { timeout: 30000 });
  await page.click("#genRun");
  const buf = await check("dibuat");
  fs.writeFileSync(out, buf);
  if (shot) await page.screenshot({ path: shot, fullPage: true });
  // muat ulang add-in: jurnal tambahan harus masih ada
  await page.reload();
  await page.waitForFunction(() => window.__tplGen && document.querySelector("#genJournal").options.length > 0);
  const opts = await page.$$eval("#genJournal option", (o) => o.map((x) => x.value));
  console.log("setelah muat ulang:", opts.filter((v) => v.startsWith("custom:")));
  await page.click('.tab[data-tab="gen"]');
  await page.waitForSelector('.gitem[data-k="title"]', { timeout: 30000 });
  await page.selectOption("#genJournal", opts.find((v) => v.startsWith("custom:")));
  await page.waitForTimeout(400);
  await page.waitForSelector('.gitem[data-k="title"]', { timeout: 30000 });
  await page.click("#genRun");
  await check("setelah muat ulang");
  console.log("profil Tempel & Rapikan:", await page.$$eval("#profileSelect option", (o) => o.map((x) => x.textContent)));
  console.log("error halaman:", errs.length ? errs : "tidak ada");
  await browser.close(); srv.close();
});
