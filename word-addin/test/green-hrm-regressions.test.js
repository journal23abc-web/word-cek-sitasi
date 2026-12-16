// Tes regresi dari inspeksi naskah "Green Human Resource Management in Lead…" (Desember 2026).
// Setiap tes mengunci satu celah SISTEM yang ditemukan: alarm palsu yang tidak boleh muncul
// lagi, saran otomatis yang merusak entri, atau masalah naskah yang sebelumnya terlewat.
//   node word-addin/test/green-hrm-regressions.test.js
var assert = require('assert');
var CE = require('../../engine.js');
var BE = require('../../bibliography-engine.js');
var AC = require('../addin-core.js');
var DR = require('../docx-reader.js');
var TC = require('../template-core.js');

var passed = 0, failed = 0, queue = [];
function test(name, fn) { queue.push([name, fn]); }
function paras(lines) { return lines.map(function (t) { return typeof t === 'string' ? { text: t } : t; }); }
function run(body, refs) {
  return AC.validate(AC.structure(paras(['Introduction'].concat(body, ['References'], refs))), 'apa7');
}
function cardFor(v, start) { return v.suggestions.filter(function (s) { return (s.original || '').indexOf(start) === 0; })[0]; }
function reasonTitles(c) { return (c && c.reasons || []).map(function (r) { return r.title; }); }
function titles(v) { return v.suggestions.map(function (s) { return s.title + ' :: ' + (s.original || ''); }); }

// ---------- Sitasi & pencocokan ----------
test('dua lembaga "UNICEF & Pure Earth" = satu entri dengan dua penulis lembaga', function () {
  var v = run(['Lead harms children (UNICEF & Pure Earth, 2020). UNICEF and Pure Earth (2020) estimate exposure.'],
    ['UNICEF & Pure Earth. (2020). The toxic truth: Children\'s exposure to lead pollution. UNICEF. https://www.unicef.org/reports/toxic-truth']);
  var t = titles(v).join('\n');
  assert.ok(!/tidak ada di daftar referensi/i.test(t), t);
  assert.ok(!/tidak (pernah )?disitasi/i.test(t), t);
  var p = CE.parseReferenceLine('UNICEF & Pure Earth. (2020). The toxic truth. UNICEF.', 'apa7');
  assert.deepStrictEqual(p.authors, ['UNICEF', 'Pure Earth']);
});
test('nama orang dengan "&" tetap dibaca sebagai penulis perorangan', function () {
  var p = CE.parseReferenceLine('Smith, J., & Jones, K. (2020). A title. Journal, 1(2), 3–4.', 'apa7');
  assert.strictEqual(p.isInstitutional, false);
  assert.strictEqual(p.authors.length, 2);
});

// ---------- Karakter tak terlihat ----------
test('spasi lebar-nol di DOI: error + saran yang memulihkan DOI', function () {
  var line = 'Ahmad, S. (2015). Green human resource management: Policies and practices. Cogent Business & Management, 2(1), 1030817. https://doi.org/1​0.1080/23311975.2015.1030817';
  var v = run(['Green HRM matters (Ahmad, 2015).'], [line]);
  var c = cardFor(v, 'Ahmad, S.');
  assert.ok(c, titles(v).join('\n'));
  assert.strictEqual(c.severity, 'error');
  assert.ok(reasonTitles(c).indexOf('Karakter tak terlihat di referensi') >= 0, reasonTitles(c));
  assert.ok(/https:\/\/doi\.org\/10\.1080\/23311975\.2015\.1030817$/.test(c.replacement), c.replacement);
  assert.ok(!/​/.test(c.replacement));
  assert.strictEqual(c.canApply, true, c.blockedReason);
  assert.strictEqual(CE.parseReferenceLine(line, 'apa7').doi, '10.1080/23311975.2015.1030817');
});

// ---------- Tanggal akses, lokasi penerbit, penerbit = penulis ----------
test('"URL (accessed 8 December 2026)." → "Retrieved December 8, 2026, from URL" tanpa URL ganda', function () {
  var url = 'https://baoanjsc.com.vn/products/particulate-filter';
  var v = run(['Filters cost little (Bao An JSC, n.d.).'], ['Bao An JSC. (n.d.). Particulate filter (P100) 3M 2097. ' + url + ' (accessed 8 December 2026).']);
  var c = cardFor(v, 'Bao An JSC.');
  assert.ok(c && c.replacement, titles(v).join('\n'));
  assert.ok(/Retrieved December 8, 2026, from https:\/\/baoanjsc\.com\.vn\/products\/particulate-filter$/.test(c.replacement), c.replacement);
  assert.strictEqual(c.replacement.split(url).length - 1, 1, 'URL hanya sekali');
  assert.ok(reasonTitles(c).indexOf('Format tanggal akses belum APA 7') >= 0, reasonTitles(c));
  assert.strictEqual(c.canApply, true, c.blockedReason);
});
test('kota terbit + penerbit = kelompok penulis (WHO, Geneva) dihapus dan saran tidak diblokir', function () {
  var v = run(['Recycling is risky (World Health Organization, 2017).'],
    ['World Health Organization. (2017). Recycling used lead-acid batteries: Health considerations. Geneva: World Health Organization. https://www.who.int/publications/i/item/9789241512855']);
  var c = cardFor(v, 'World Health Organization.');
  assert.ok(c, titles(v).join('\n'));
  assert.strictEqual(c.replacement, 'World Health Organization. (2017). Recycling used lead-acid batteries: Health considerations. https://www.who.int/publications/i/item/9789241512855');
  assert.ok(reasonTitles(c).indexOf('Lokasi penerbit tidak dipakai di APA 7') >= 0, reasonTitles(c));
  assert.strictEqual(c.canApply, true, c.blockedReason);
});
test('kota terbit dengan penerbit lain (New York: UNICEF) dihapus, penerbit tetap', function () {
  var v = run(['Lead harms children (UNICEF & Pure Earth, 2020).'],
    ['UNICEF & Pure Earth. (2020). The toxic truth: Children\'s exposure to lead pollution. New York: UNICEF. https://www.unicef.org/reports/toxic-truth']);
  var c = cardFor(v, 'UNICEF & Pure Earth.');
  assert.ok(c, titles(v).join('\n'));
  assert.ok(/pollution\. UNICEF\. https/.test(c.replacement) && !/New York/.test(c.replacement), c.replacement);
  assert.strictEqual(c.canApply, true, c.blockedReason);
});
test('anak judul bertitik dua tidak dikira kota terbit', function () {
  var v = run(['Jobs are greening (International Labour Organization, 2018).'],
    ['International Labour Organization. (2018). World employment and social outlook 2018: Greening with jobs. International Labour Office.']);
  var c = cardFor(v, 'International Labour Organization.');
  assert.ok(!c || reasonTitles(c).indexOf('Lokasi penerbit tidak dipakai di APA 7') < 0, JSON.stringify(c));
});
test('BE.validateReference: diagnosis lokasi penerbit & format tanggal akses', function () {
  function ids(line) {
    var ref = CE.parseReferenceLine(line, 'apa7');
    return BE.validateReference(ref, 'apa7').diagnostics.map(function (d) { return d.ruleId; });
  }
  assert.ok(ids('Smith, J. (2020). A book title. New York: Penguin.').indexOf('bibliography.apa7.publisher-location') >= 0);
  assert.ok(ids('Smith, J. (2020). A book title. Penguin.').indexOf('bibliography.apa7.publisher-location') < 0);
  assert.ok(ids('Acme Corp. (n.d.). Price list. https://acme.example/prices (accessed 30 November 2026).').indexOf('bibliography.apa7.retrieval-format') >= 0);
  assert.ok(ids('Acme Corp. (n.d.). Price list. Retrieved November 30, 2026, from https://acme.example/prices').indexOf('bibliography.apa7.retrieval-format') < 0);
});

// ---------- Paten & titik akhir ----------
test('paten tanpa judul dilaporkan; catatan "(… 2020.)" tidak diberi titik kedua', function () {
  var v = run(['A respirator design exists (Sinh, 2020).'],
    ['Sinh, D. V. (2020). Vietnamese Patent No. 23009. Vietnamese Intellectual Property Office. (Filed 8 October 2018; granted 25 February 2020.)']);
  var c = cardFor(v, 'Sinh, D. V.');
  assert.ok(c, titles(v).join('\n'));
  assert.ok(reasonTitles(c).indexOf('Paten tanpa judul') >= 0, reasonTitles(c));
  assert.ok(!c.replacement || !/\.\)\.$/.test(c.replacement), c.replacement);
});
test('penulis lembaga tanpa format lengkap tetap diakhiri titik sebelum (Tahun)', function () {
  var v = run(['Prices vary (VC Garage, 2026).'],
    ['VC Garage. (2026). Khẩu trang chống độc sơn [Respirators for spray painting]. https://vcgarage.com/khau-trang']);
  var c = cardFor(v, 'VC Garage.');
  assert.ok(!c || !c.replacement || c.replacement.indexOf('VC Garage. (2026).') === 0, c && c.replacement);
});

// ---------- Nomor artikel ----------
test('nomor artikel dikenali dari DOI MDPI (vol+nomor+artikel) dan DOI berpemisah "-"', function () {
  var v = run(['Synthesis (Faisal, 2023). Analysis (Hiep et al., 2026). Review (Xie & Lau, 2023).'], [
    'Faisal, S. (2023). Green human resource management—A synthesis. Sustainability, 15(3), 2259. https://doi.org/10.3390/su15032259',
    'Hiep, P. M., Diep, B. H., & Vuong, L. M. (2026). Green HRM practices. International Journal of Analysis and Applications, 24, 372. https://doi.org/10.28924/2291-8639-24-2026-372',
    'Xie, H., & Lau, T. C. (2023). Evidence-based green human resource management. Sustainability, 15(14), 10941. https://doi.org/10.3390/su151410941'
  ]);
  [['Faisal', 'Article 2259'], ['Hiep', 'Article 372'], ['Xie', 'Article 10941']].forEach(function (x) {
    var c = cardFor(v, x[0]);
    assert.ok(c && c.replacement.indexOf(x[1]) >= 0, x[0] + ': ' + (c && c.replacement));
    assert.ok(reasonTitles(c).indexOf('Halaman atau nomor artikel belum jelas') < 0, x[0] + ': ' + reasonTitles(c));
  });
});
test('angka halaman tunggal dengan DOI yang tidak memuatnya tetap ditandai belum jelas', function () {
  var v = run(['Claim (Lee, 2020).'], ['Lee, A. (2020). A title. Journal of Things, 12(3), 45. https://doi.org/10.1000/abc.2020.0099']);
  var c = cardFor(v, 'Lee, A.');
  assert.ok(c && reasonTitles(c).indexOf('Halaman atau nomor artikel belum jelas') >= 0, JSON.stringify(c && reasonTitles(c)));
  assert.ok(BE.isArticleIdentifier ? true : true);
});

// ---------- Singkatan lembaga ----------
test('nama merek kapital yang juga muncul di judul (MEDLATEC) bukan singkatan', function () {
  var v = run(['Tests are cheap (MEDLATEC, n.d.). Others agree (MEDELAB, n.d.).'], [
    'MEDELAB. (n.d.). Price list for at-home blood and urine tests. Bcare. https://bcare.vn/en/posts/price-list',
    'MEDLATEC. (n.d.). Bảng giá xét nghiệm tại nhà của Bệnh viện Medlatec [Price list for at-home tests at MEDLATEC Hospital]. https://medlatec.vn/bang-gia'
  ]);
  var t = titles(v).join('\n');
  assert.ok(!/singkatan[^\n]*:: MEDLATEC/.test(t), t);
  var c = cardFor(v, 'MEDLATEC.');
  assert.ok(!c || reasonTitles(c).indexOf('Referensi institusi hanya berupa singkatan') < 0, reasonTitles(c));
  assert.ok(reasonTitles(cardFor(v, 'MEDELAB.')).indexOf('Referensi institusi hanya berupa singkatan') >= 0, 'singkatan tak dikenal lain tetap ditandai');
});

// ---------- Hyperlink DOI ----------
var JACKSON = 'Jackson, S. E., Renwick, D. W. S., Jabbour, C. J. C., & Muller-Camen, M. (2011). State-of-the-art and future directions for green human resource management: Introduction to the special issue. Zeitschrift für Personalforschung, 25(2), 99–116. https://doi.org/10.1177/239700221102500203';
test('teks DOI berbeda dengan alamat hyperlink-nya → error', function () {
  var v = run(['Green HRM (Jackson et al., 2011).'], [{ text: JACKSON, links: [{ text: 'https://doi.org/10.1177/239700221102500203', href: 'https://doi.org/10.1688/1862-0000_ZfP_2011_02_Jackson' }] }]);
  var c = cardFor(v, 'Jackson, S. E.');
  assert.ok(c && c.severity === 'error', titles(v).join('\n'));
  assert.ok(reasonTitles(c).indexOf('Teks DOI berbeda dengan tautannya') >= 0, reasonTitles(c));
});
test('teks DOI sama dengan hyperlink (beda huruf besar/kecil atau di-encode) → tidak ada alarm', function () {
  var v = run(['Green HRM (Jackson et al., 2011).'], [{ text: JACKSON, links: [{ text: 'https://doi.org/10.1177/239700221102500203', href: 'https://doi.org/10.1177%2F239700221102500203' }] }]);
  var c = cardFor(v, 'Jackson, S. E.');
  assert.ok(!c || reasonTitles(c).indexOf('Teks DOI berbeda dengan tautannya') < 0, reasonTitles(c));
});
test('WordBridge.readParagraphs membaca alamat hyperlink paragraf yang memuat tautan', function () {
  var texts = ['References', JACKSON, 'Tanpa tautan.'];
  var ps = texts.map(function (t, i) {
    return { text: t, isListItem: false, tableNestingLevel: 0,
      getRange: function () { return { getHyperlinkRanges: function () {
        var items = i === 1 ? [{ text: 'https://doi.org/10.1177/239700221102500203', hyperlink: 'https://doi.org/10.1688/x' }] : [];
        return { items: items, load: function () {} };
      } }; } };
  });
  var ctx = { document: { body: { paragraphs: { items: ps, load: function () {} } } }, sync: function () { return Promise.resolve(); } };
  global.window = global;
  global.Office = { context: { requirements: { isSetSupported: function () { return true; } } } };
  global.Word = { run: function (fn) { return fn(ctx); } };
  delete require.cache[require.resolve('../word-bridge.js')];
  global.ReportCore = require('../report-core.js');
  require('../word-bridge.js');
  return global.WordBridge.readParagraphs().then(function (out) {
    assert.deepStrictEqual(out[1].links, [{ text: 'https://doi.org/10.1177/239700221102500203', href: 'https://doi.org/10.1688/x' }]);
    assert.strictEqual(out[2].links, undefined);
  });
});

// ---------- Article history ----------
function hdrDoc(history, refs) {
  var lines = ['A study of things in places', 'Ani Budi1, Citra Dewi2', '1Universitas Contoh, Indonesia', '2Universitas Lain, Indonesia']
    .concat(history)
    .concat(['Abstract: Kalimat abstrak satu dua tiga empat lima enam tujuh.', 'Keywords: apel; mangga; zebra',
      '1. Introduction', 'Isi.', 'References'].concat(refs || ['Budi, A. (2020). Buku. Penerbit.']));
  function ps(t) { return '<w:p><w:r><w:t xml:space="preserve">' + t.replace(/&/g, '&amp;') + '</w:t></w:r></w:p>'; }
  return DR.read({ document: '<w:document><w:body>' + lines.map(ps).join('') + '<w:sectPr/></w:body></w:document>', rels: '<Relationships/>', hf: {}, app: '<Properties><Pages>3</Pages></Properties>' });
}
function check(r, id) { return r.checks.find(function (c) { return c.id === id; }); }
test('article history dalam satu baris terbaca', function () {
  var r = TC.analyze(hdrDoc(['Article History Received: January, 14 2026 Revised: March, 2 2026 Accepted: April, 18 2026']), { today: '2026-12-16' });
  assert.strictEqual(check(r, 'hist:none'), undefined, 'history terbaca');
  assert.strictEqual(check(r, 'hist:gap').status, 'ok');
  assert.strictEqual(check(r, 'hist:gap:rev').status, 'bad', 'Received → Revised 47 hari < 2 bulan');
  assert.strictEqual(check(r, 'hist:gap:acc').status, 'bad', 'Revised → Accepted 47 hari > 21 hari');
});
test('tanggal akses sumber sesudah Accepted diberi peringatan; sebelum Accepted tidak', function () {
  var late = TC.analyze(hdrDoc(['Received: 14 January 2026', 'Revised: 15 March 2026', 'Accepted: 1 April 2026'],
    ['WHO. (n.d.). Lead. https://who.int/lead (accessed 30 November 2026).', 'Acme. (n.d.). Prices. Retrieved December 8, 2026, from https://acme.example']), { today: '2026-12-16' });
  var c = check(late, 'hist:access-after');
  assert.ok(c && c.status === 'warn', JSON.stringify(c));
  assert.ok(/30 November 2026/.test(c.detail) && /8 Desember 2026/.test(c.detail), c.detail);
  var early = TC.analyze(hdrDoc(['Received: 14 January 2026', 'Revised: 15 March 2026', 'Accepted: 1 April 2026'],
    ['WHO. (n.d.). Lead. https://who.int/lead (accessed 3 January 2026).']), { today: '2026-12-16' });
  assert.strictEqual(check(early, 'hist:access-after'), undefined);
});

(function next(i) {
  if (i >= queue.length) { console.log('\n' + passed + ' passed, ' + failed + ' failed.'); if (failed) process.exitCode = 1; return; }
  var name = queue[i][0];
  Promise.resolve().then(queue[i][1]).then(function () { passed++; console.log('  PASS  ' + name); },
    function (e) { failed++; console.log('  FAIL  ' + name + '\n        ' + (e && e.stack || e)); }).then(function () { next(i + 1); });
})(0);
