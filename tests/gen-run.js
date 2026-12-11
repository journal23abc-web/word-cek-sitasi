// node tests/gen-run.js <naskah.docx> <out.docx> [jurnal]
const fs = require("fs"), path = require("path");
const JSZip = require("/opt/node-tools/node_modules/jszip");
global.TplMath = require("../src/math.js");
const E = require("../src/engine.js");
global.TplEngine = E;
global.TplMeta = require("../src/meta.js");
const G = require("../src/docgen.js");
(async () => {
  const [src, out, base = "jepsi"] = process.argv.slice(2);
  const profile = E.presetFor(base);
  const r = await G.generate({ source: fs.readFileSync(src), skeleton: fs.readFileSync(path.join(__dirname, "../src", G.SKELETONS[base])), profile, JSZip, base });
  fs.writeFileSync(out, await r.zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  const { meta, ...rest } = r.report; console.log(JSON.stringify(rest, null, 1));
})().catch((e) => { console.error(e); process.exit(1); });
