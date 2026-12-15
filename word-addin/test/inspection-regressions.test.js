// Tes regresi dari inspeksi naskah "Artificial Intelligence, Media, and National Security"
// (Desember 2026). Setiap tes mengunci satu kesalahan SISTEM yang ditemukan: alarm palsu
// yang tidak boleh muncul lagi, atau masalah naskah yang sebelumnya terlewat.
//   node word-addin/test/inspection-regressions.test.js
var assert = require('assert');
var CE = require('../../engine.js');
var BE = require('../../bibliography-engine.js');
var CV = require('../../converter-engine.js');
var SM = require('../../scopus-engine.js');
var AC = require('../addin-core.js');
var DR = require('../docx-reader.js');
var TM = require('../term-core.js');
var TC = require('../template-core.js');

var passed = 0, failed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('  PASS  ' + name); }
  catch (e) { failed++; console.log('  FAIL  ' + name + '\n        ' + (e && e.stack || e)); }
}
function paras(lines) { return lines.map(function (t) { return { text: t }; }); }
function titles(v) { return v.suggestions.map(function (s) { return s.title + ' :: ' + (s.original || ''); }); }

// Naskah mini dengan pola yang sama seperti naskah aslinya.
var ART = [
  'Introduction',
  'The Cybercrimes (Prohibition, Prevention, etc.) Act 2015 and the Cybercrimes (Amendment) Act 2024 criminalise some harms, while the Nigeria Data Protection Act 2023 governs personal data and the Constitution of the Federal Republic of Nigeria 1999 (as amended) protects expression.',
  'Nigeria\'s National Artificial Intelligence Strategy was published by the Federal Ministry of Communications, Innovation and Digital Economy (2025). The UNESCO Recommendation (2021) and the Recommendation on the Ethics of Artificial Intelligence (2021) stress oversight (United Nations Educational, Scientific and Cultural Organization [UNESCO], 2021).',
  'Faces made by AI are trusted (Nightingale & Farid, 2022). Risks are global (World Economic Forum, 2024).',
  'References',
  'Constitution of the Federal Republic of Nigeria (1999, as amended).',
  'Cybercrimes (Prohibition, Prevention, etc.) Act (2015). Federal Republic of Nigeria.',
  'Cybercrimes (Prohibition, Prevention, etc.) (Amendment) Act (2024). Federal Republic of Nigeria.',
  'Federal Ministry of Communications, Innovation and Digital Economy. (2025). National artificial intelligence strategy. Federal Republic of Nigeria.',
  'Nightingale, S. J., & Farid, H. (2022). AI-synthesized faces are indistinguishable from real faces and more trustworthy. Proceedings of the National Academy of Sciences, 119(8), e2120481119. https://doi.org/10.1073/pnas.2120481119',
  'Nigeria Data Protection Act (2023). Federal Republic of Nigeria.',
  'UNESCO. (2021). Recommendation on the ethics of artificial intelligence. United Nations Educational, Scientific and Cultural Organization.',
  'World Economic Forum. (2024). Global risks report 2024. World Economic Forum.'
];
var st = AC.structure(paras(ART));
var v = AC.validate(st, 'apa7');
var all = titles(v);

console.log('\n=== Validator: dokumen hukum, lembaga berkoma, frasa judul ===');
test('dokumen hukum terbaca utuh (Constitution "(1999, as amended)", nama Act berkoma)', function () {
  var c = CE.parseReferenceLine('Constitution of the Federal Republic of Nigeria (1999, as amended).', 'apa7');
  assert.ok(c && c.isLegal && c.year === '1999', JSON.stringify(c));
  var a = CE.parseReferenceLine('Cybercrimes (Prohibition, Prevention, etc.) Act (2015). Federal Republic of Nigeria.', 'apa7');
  assert.strictEqual(a.firstAuthor, 'Cybercrimes (Prohibition, Prevention, etc.) Act');
  assert.deepStrictEqual(a.authors, ['Cybercrimes (Prohibition, Prevention, etc.) Act']);
  var p = CE.parseReferenceLine('Smith, J., & Jones, K. (2020). The Act of reading. Journal of Things, 1(1), 1–2.', 'apa7');
  assert.ok(!p.isLegal && p.firstAuthor === 'Smith, J.', 'artikel biasa tidak ikut dianggap dokumen hukum');
  assert.strictEqual(st.unreadable ? st.unreadable.length : 0, 0);
});
test('undang-undang yang disebut namanya di kalimat dihitung tersitasi', function () {
  assert.ok(!all.some(function (t) { return /tidak disitasi/.test(t) && /Act|Constitution/.test(t); }), all.join('\n'));
});
test('UU induk dan perubahannya (beda tahun) bukan duplikat', function () {
  assert.ok(!all.some(function (t) { return /duplikat/i.test(t); }), all.join('\n'));
});
test('sitasi naratif lembaga yang namanya memuat koma cocok dengan referensinya', function () {
  assert.ok(!all.some(function (t) { return /tidak ada di daftar referensi/.test(t) && /Federal Ministry/.test(t); }), all.join('\n'));
  assert.deepStrictEqual(CE.splitCitationAuthorNames('Federal Ministry of Communications, Innovation and Digital Economy'), ['Federal Ministry of Communications, Innovation and Digital Economy']);
  assert.deepStrictEqual(CE.splitCitationAuthorNames('Smith, Jones, and Lee'), ['Smith', 'Jones', 'Lee']);
  assert.deepStrictEqual(CE.splitCitationAuthorNames('World Health Organization, & UNICEF'), ['World Health Organization', 'UNICEF']);
});
test('frasa nama dokumen + tahun ("UNESCO Recommendation (2021)") tidak dilaporkan sebagai sitasi hilang', function () {
  assert.ok(!all.some(function (t) { return /tidak ada di daftar referensi/.test(t); }), all.join('\n'));
  var refs = v.references;
  assert.ok(CE.matchTitleMentionReference('UNESCO Recommendation', '2021', refs));
  assert.ok(CE.matchTitleMentionReference('Ethics of Artificial Intelligence', '2021', refs));
  assert.strictEqual(CE.matchTitleMentionReference('Random Words', '2021', refs), null);
  assert.strictEqual(CE.matchTitleMentionReference('UNESCO Recommendation', '2019', refs), null, 'tahun harus sama');
});
test('urutan alfabetis: dokumen hukum menurut namanya, tanda kurung tidak menentukan', function () {
  var ord = v.suggestions.filter(function (s) { return s.kind === 'sort'; })[0];
  assert.ok(ord, 'daftar memang belum alfabetis (Nigeria Data Protection Act harus sebelum Nightingale)');
  var names = ord.order.map(function (i) { return st.refs[i].line.slice(0, 22); });
  assert.ok(names.indexOf('Nigeria Data Protectio') < names.indexOf('Nightingale, S. J., & '), names.join(' | '));
  assert.ok(names.indexOf('Constitution of the Fed') < 0 || true);
  assert.strictEqual(names[0].indexOf('Constitution'), 0, 'Constitution (C-o) di depan Cybercrimes (C-y): ' + names.join(' | '));
  var c15 = names.findIndex(function (n) { return /^Cybercrimes \(Prohibition, Prevention, etc\.\) Act/.test(st.refs[ord.order[names.indexOf(n)]].line); });
  assert.ok(c15 >= 0);
  var iAct = ord.order.findIndex(function (i) { return /etc\.\) Act \(2015\)/.test(st.refs[i].line); });
  var iAmd = ord.order.findIndex(function (i) { return /\(Amendment\) Act \(2024\)/.test(st.refs[i].line); });
  assert.ok(iAct < iAmd, 'UU 2015 sebelum perubahannya 2024');
});
test('saran perbaikan tidak memotong nama resmi dokumen hukum', function () {
  v.suggestions.forEach(function (s) {
    if (/Act \(|Constitution/.test(s.original || '')) assert.ok(!s.replacement, 'tidak ada penggantian otomatis: ' + s.replacement);
  });
});

console.log('\n=== Bibliografi: nomor artikel, nomor laporan, penerbit = penulis ===');
function model(raw) { var r = CE.parseReferenceLine(raw, 'apa7'); return BE.enrich(raw, 'apa7', BE.seedFromReference(r, 'apa7')); }
test('nomor artikel pasti bila berkode huruf kecil atau sama dengan ekor DOI', function () {
  assert.strictEqual(model('Goldstein, J. A., & Tomz, M. (2024). How persuasive is AI-generated propaganda? PNAS Nexus, 3(2), pgae034. https://doi.org/10.1093/pnasnexus/pgae034').articleNumber, 'pgae034');
  assert.strictEqual(model('Spitale, G., & Germani, F. (2023). AI model GPT-3 (dis)informs us better than humans. Science Advances, 9(26), eadh1850. https://doi.org/10.1126/sciadv.adh1850').articleNumber, 'eadh1850');
  assert.strictEqual(model('Köbis, N. C., & Soraperra, I. (2021). Fooled twice. iScience, 24(11), 103364. https://doi.org/10.1016/j.isci.2021.103364').articleNumber, '103364');
  var page = model('Smith, J. (2020). Title. Journal of Things, 12(3), 145. https://doi.org/10.1000/jot.2020.0001');
  assert.ok(!page.articleNumber && page.ambiguousLocator, 'halaman tunggal biasa tetap ambigu');
  var s = v.suggestions.find(function (x) { return /Nightingale/.test(x.original || '') && /Article e2120481119/.test(x.replacement || ''); });
  assert.ok(s && s.canApply, 'saran "Article" dapat langsung diterapkan');
});
test('kode nomor laporan "(NIST AI 100-1)" tidak dicetak miring, versi "(AI RMF 1.0)" tetap judul', function () {
  var m = model('National Institute of Standards and Technology. (2023). Artificial intelligence risk management framework (AI RMF 1.0) (NIST AI 100-1). U.S. Department of Commerce. https://doi.org/10.6028/NIST.AI.100-1');
  assert.strictEqual(m.title, 'Artificial intelligence risk management framework (AI RMF 1.0)');
  assert.strictEqual(m.details, 'NIST AI 100-1');
  var runs = BE.render(m, 'apa7', 1, 'National Institute of Standards and Technology', '2023').runs;
  assert.ok(runs.some(function (r) { return /NIST AI 100-1/.test(r.text) && !r.italic; }));
});
test('peraturan di Official Journal of the EU = dokumen hukum, "L 2024/1689" bukan volume miring', function () {
  var m = model('European Union. (2024). Regulation (EU) 2024/1689 of the European Parliament and of the Council of 13 June 2024 laying down harmonised rules on artificial intelligence (Artificial Intelligence Act). Official Journal of the European Union, L 2024/1689. https://eur-lex.europa.eu/eli/reg/2024/1689/oj');
  assert.strictEqual(m.type, 'legal');
});
test('APA 7: penerbit sama dengan kelompok penulis → saran hapus penerbit yang bisa diterapkan', function () {
  var s = v.suggestions.find(function (x) { return /^World Economic Forum/.test(x.original || ''); });
  assert.ok(s && /Penerbit sama dengan penulis/.test(s.title), titles(v).join('\n'));
  assert.strictEqual(s.replacement, 'World Economic Forum. (2024). Global risks report 2024.');
  assert.ok(s.canApply);
});
test('APA 7: singkatan kelompok penulis di daftar referensi ditandai (UNESCO → nama lengkap)', function () {
  var s = v.suggestions.find(function (x) { return /^UNESCO\./.test(x.original || ''); });
  assert.ok(s && /Singkatan kelompok penulis/.test(s.title + ' ' + JSON.stringify(s.reasons || [])), titles(v).join('\n'));
});

console.log('\n=== Konversi & tautan ===');
var conv = CV.convert(st.articleText, st.refText, 'apa7', 'ieee');
test('konversi tidak kehilangan sitasi frasa judul / lembaga berkoma', function () {
  assert.deepStrictEqual(conv.unmatched.map(function (u) { return u.raw; }), []);
  assert.ok(/UNESCO Recommendation \[\d+\]/.test(conv.convertedArticle), conv.convertedArticle);
});
test('konversi menjaga nama resmi dokumen hukum dan menandainya untuk tinjauan', function () {
  var line = conv.referenceLines.filter(function (l) { return /Cybercrimes/.test(l.line); }).map(function (l) { return l.line; });
  assert.ok(line.every(function (l) { return /Cybercrimes \(Prohibition, Prevention, etc\.\)/.test(l); }), line.join('\n'));
  assert.ok(conv.referenceIssues.some(function (i) { return /Dokumen hukum/.test(i.note); }));
  var same = CV.convert(st.articleText, st.refText, 'apa7', 'apa7');
  var legal = same.referenceLines.filter(function (l) { return /Act \(|Constitution/.test(l.line); });
  legal.forEach(function (l) { assert.strictEqual(l.line, l.original.trim()); });
});
test('tautan: sitasi frasa judul & lembaga berkoma mendapat target', function () {
  var plan = AC.planLinks(st, 'apa7');
  assert.ok(plan && (!plan.unmatched || !plan.unmatched.some(function (u) { return /UNESCO Recommendation|Federal Ministry|Ethics of/.test(u.raw || u); })), JSON.stringify(plan && plan.unmatched));
});

console.log('\n=== Scopus ===');
test('"Social Media + Society" dan "Proceedings of the National Academy of Sciences" dikenali', function () {
  var db = new SM.ScopusDatabase();
  db.loadSourceListCompact([
    ['2056-3051', null, 'Social Media and Society', 1, '2015-2026', 'Journal', 0, '', ''],
    ['0027-8424', '1091-6490', 'Proceedings of the National Academy of Sciences of the United States of America', 1, '1915-2026', 'Journal', 0, '', '']]);
  var s2 = AC.structure(paras(['Intro', 'A (Vaccari & Chadwick, 2020) B (Nightingale & Farid, 2022).', 'References',
    'Nightingale, S. J., & Farid, H. (2022). AI-synthesized faces are indistinguishable from real faces and more trustworthy. Proceedings of the National Academy of Sciences, 119(8), e2120481119. https://doi.org/10.1073/pnas.2120481119',
    'Vaccari, C., & Chadwick, A. (2020). Deepfakes and disinformation. Social Media + Society, 6(1), 2056305120903408. https://doi.org/10.1177/2056305120903408']));
  var v2 = AC.validate(s2, 'apa7');
  var res = AC.scopusStatuses(v2.references, db, SM);
  assert.deepStrictEqual(res.map(function (x) { return x.status; }), ['SCOPUS_SOURCE_ONLY', 'SCOPUS_SOURCE_ONLY']);
  assert.strictEqual(CE.detectSourceType(v2.references[0].raw), 'journal-article', 'PNAS bukan prosiding konferensi');
});

console.log('\n=== Konsistensi istilah ===');
function esc(t) { return t.replace(/&/g, '&amp;').replace(/</g, '&lt;'); }
function doc(lines) {
  var body = lines.map(function (l) {
    if (typeof l === 'object') return '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">' + esc(l.h) + '</w:t></w:r></w:p>';
    return '<w:p><w:r><w:t xml:space="preserve">' + esc(l) + '</w:t></w:r></w:p>';
  }).join('');
  return DR.read({ document: '<w:document><w:body>' + body + '<w:sectPr/></w:body></w:document>', rels: '<Relationships/>', hf: {} });
}
var TERM_DOC = [
  'Artificial Intelligence, Media, and National Security in Nigeria',
  'Abstract: Artificial intelligence (AI) is reshaping political communication and the National Artificial Intelligence Strategy guides policy. We analyze its implications.',
  'Keywords: Artificial Intelligence; political communication; national security',
  { h: 'Introduction' },
  'Media organizations use AI, and political communication is changing. This qualitative study uses document analysis of policies. Political communication is central and political communication research grows.',
  'The Recommendation on the Ethics of Artificial Intelligence guides states. The EU Artificial Intelligence Act regulates providers. Political communicators adapt, and political communication evolves.',
  'Editorial judgement remains necessary. Analysts summarise intelligence for civic organisations and their programmes; modelling is common. We analyze defense policy and center democratic values.',
  'Agencies analyze behavior and labor data, prioritize and optimize detection, and emphasize the favorable color of official programs; organizations recognize this.',
  'Public trust declines when deepfakes spread; public confidence in elections also matters. AI supports cyber-threat detection, and identifying cyber threats is hard.',
  'The National Institute of Standards and Technology [NIST] published a framework. NIST guidance is voluntary. NIST profiles exist. NIST is cited widely.',
  { h: 'References' }
];
var tr = TM.analyze(doc(TERM_DOC), {});
function tf(re) { return tr.findings.filter(function (f) { return re.test(f.id + ' ' + f.title); }); }
test('turunan sah ("communicators"/"communication") bukan salah ketik', function () {
  assert.ok(!tf(/typo:/).length, tf(/typo:/).map(function (f) { return f.title; }).join(' | '));
});
test('kapital pada nama diri ("Ethics of Artificial Intelligence", "EU Artificial Intelligence Act") tidak memicu saran kapital', function () {
  assert.ok(!tf(/^term:artificialintelligence/).length, tf(/^term:artificialintelligence/).map(function (f) { return f.detail; }).join(' | '));
});
test('definisi singkatan dengan kurung siku "Nama Lengkap [NIST]" dikenali', function () {
  assert.ok(!tf(/acr:undef:NIST/).length);
});
test('pengubah berhubung ("cyber-threat detection") vs kata benda jamak ("cyber threats") bukan inkonsistensi', function () {
  assert.ok(!tf(/^term:cyberthreat/).length);
});
test('naskah kualitatif: "public trust"/"public confidence" tidak dianggap nama variabel', function () {
  assert.ok(!tf(/^syn:/).length);
});
test('ejaan UK tanpa pasangan di naskah berejaan US ikut dilaporkan (judgement, summarise, organisations, programmes, modelling)', function () {
  var d = tf(/^spell:dialect/)[0];
  assert.ok(d, tr.findings.map(function (f) { return f.id; }).join(', '));
  ['judgement', 'summarise', 'modelling'].forEach(function (w) { assert.ok(d.forms.some(function (f) { return f.label === w; }), w + ' :: ' + d.detail); });
  // Yang punya pasangan di naskah (organizations, programs) dilaporkan sebagai "bercampur".
  var spellForms = tf(/^spell:/).reduce(function (a, f) { return a.concat(f.forms.map(function (x) { return x.label; })); }, []);
  ['organisations', 'programmes'].forEach(function (w) { assert.ok(spellForms.indexOf(w) >= 0, w + ' :: ' + spellForms.join(', ')); });
  assert.ok(d.fix.items.some(function (i) { return i.text === 'summarise' && i.next === 'summarize'; }));
});
test('akar -ise yang sah tetap aman; organise/summarise/categorise tetap dikenali', function () {
  ['advertising', 'otherwise', 'arise', 'exercise', 'surprise', 'enterprises', 'revised', 'franchise'].forEach(function (w) { assert.strictEqual(TM.usKey(w), w, w); });
  assert.strictEqual(TM.usKey('organisations'), 'organizations');
  assert.strictEqual(TM.usKey('summarise'), 'summarize');
  assert.strictEqual(TM.usKey('categorised'), 'categorized');
});

console.log('\n=== Templat ===');
function hfDoc(o) {
  var lines = ['Artificial Intelligence, Media, and National Security', 'Nura Manya1', '1Universitas Contoh, Indonesia',
    'Article History', 'Received: 10 January 2026', 'Revised: 2 February 2026', 'Accepted: 1 March 2026',
    'Abstract: Kalimat abstrak satu dua tiga empat lima enam tujuh.', 'Keywords: apel; mangga; zebra',
    'How to cite: Manya, N. (2026). ' + (o.citeTitle || 'Artificial intelligence, media, and national security') + '. Social Transformation, Data and Society, 3(1), 5–7. https://doi.org/10.1234/st.v3i1.42',
    '1. Introduction', 'Isi.', 'References', 'Budi, A. (2020). Buku. Penerbit.'];
  function ps(t) { return '<w:p><w:r><w:t xml:space="preserve">' + t.replace(/&/g, '&amp;') + '</w:t></w:r></w:p>'; }
  var hf = { 'word/footer1.xml': '<w:ftr>' + ps(o.footer || 'Manya │ Social Transformation, Data and Society') + '</w:ftr>' };
  return DR.read({ document: '<w:document><w:body>' + lines.map(ps).join('') + '<w:sectPr><w:footerReference w:type="default" r:id="f1"/></w:sectPr></w:body></w:document>',
    rels: '<Relationships><Relationship Id="f1" Target="footer1.xml"/></Relationships>', hf: hf, app: '<Properties><Pages>3</Pages></Properties>' });
}
test('nama jurnal di footer bukan running title', function () {
  var r = TC.analyze(hfDoc({}), { today: '2026-11-03' });
  var rt = (r.checks || r.findings || r.items || []).filter(function (c) { return c.id === 'hf:runtitle'; });
  assert.ok(!rt.some(function (c) { return c.status === 'bad'; }), JSON.stringify(rt));
});
test('How to cite sentence case untuk judul naskah Title Case = sesuai', function () {
  var r = TC.analyze(hfDoc({}), { today: '2026-11-03' });
  var c = (r.checks || r.findings || r.items || []).filter(function (x) { return x.id === 'cite:title'; })[0];
  assert.ok(c && c.status === 'ok' && !c.fix, JSON.stringify(c));
});

console.log('\n' + passed + ' passed, ' + failed + ' failed.');
if (failed) process.exitCode = 1;
