/*!
 * license.js — gerbang lisensi bersama untuk add-in Word.
 * File yang SAMA dipakai di word-template dan word-cek-sitasi; yang beda
 * hanya atribut data-produk di tag <script>:
 *
 *   <script src="license.js" data-produk="template"></script>   (word-template)
 *   <script src="license.js" data-produk="sitasi"></script>     (word-cek-sitasi)
 *
 * Pengguna memasukkan kode SEKALI. Token disimpan di perangkat, jadi update
 * kode di GitHub tidak meminta kode lagi (alamat situs tetap sama).
 */
(function (global) {
  'use strict';

  // ====== GANTI dengan URL Web App dari Apps Script (akhiran /exec) ======
  var API = 'https://script.google.com/macros/s/AKfycbwqbjlmnK2Ln7YjYrspTb0fKSp0OuI0qvizy9z_HcDQ4tcXtrsxFYnFFUNEA-6hjkZX/exec';
  // =======================================================================

  var CEK_ULANG_MS = 3 * 864e5;      // cek ulang ke server tiap 3 hari (di latar belakang)
  var OFFLINE_MAKS_MS = 14 * 864e5;  // boleh dipakai offline paling lama 14 hari sejak cek terakhir
  var NAMA = { template: 'Template Paste', sitasi: 'Cek Sitasi' };

  var doc = global.document;
  var cryptoObj = global.crypto || global.msCrypto;
  var sedangMenunggu = {};

  /* ---------- penyimpanan ---------- */
  function simpan(k, v) {
    try { if (v === null) global.localStorage.removeItem(k); else global.localStorage.setItem(k, v); } catch (e) { /* abaikan */ }
  }
  function ambil(k) { try { return global.localStorage.getItem(k); } catch (e) { return null; } }

  function uuid() {
    if (cryptoObj && cryptoObj.randomUUID) return cryptoObj.randomUUID();
    var b = new Uint8Array(16);
    cryptoObj.getRandomValues(b);
    b[6] = (b[6] & 15) | 64; b[8] = (b[8] & 63) | 128;
    var h = '';
    for (var i = 0; i < 16; i++) h += (b[i] + 256).toString(16).slice(1);
    return h.slice(0, 8) + '-' + h.slice(8, 12) + '-' + h.slice(12, 16) + '-' + h.slice(16, 20) + '-' + h.slice(20);
  }

  function idPerangkat() {
    var d = ambil('lisensi.device');
    if (!d || !/^[0-9a-f-]{36}$/.test(d)) { d = uuid(); simpan('lisensi.device', d); }
    return d;
  }

  /* ---------- server ---------- */
  function panggil(data) {
    // text/plain = "simple request": tidak ada preflight CORS ke Apps Script
    return fetch(API, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(data),
      redirect: 'follow'
    }).then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    });
  }

  /* ---------- tampilan kunci ---------- */
  // Layar kode lisensi: lapisan tembus pandang dengan blur tipis di atas panel, kotak isian semi-transparan
  // dalam warna tema produk. Panel di belakangnya tetap terlihat, tetapi tidak bisa diklik atau difokus
  // (pointer-events + atribut inert) sampai lisensi sah. Warna bisa diganti lewat atribut data-aksen.
  var AKSEN = { sitasi: '#0A7986', template: '#2b579a' };
  var aksen = '#0A7986';
  function rgba(hex, a) {
    var h = String(hex).replace('#', '');
    if (h.length === 3) h = h.replace(/./g, '$&$&');
    var n = parseInt(h, 16);
    if (isNaN(n) || h.length !== 6) return 'rgba(10,121,134,' + a + ')';
    return 'rgba(' + (n >> 16 & 255) + ',' + (n >> 8 & 255) + ',' + (n & 255) + ',' + a + ')';
  }
  function pasangGaya() {
    if (doc.getElementById('lisensi-gaya')) return;
    var s = doc.createElement('style');
    s.id = 'lisensi-gaya';
    s.textContent =
      'html.lisensi-kunci body>*:not(#lisensi-layar){pointer-events:none!important;user-select:none!important}' +
      '#lisensi-layar{position:fixed;top:0;left:0;right:0;bottom:0;z-index:2147483647;color:#1B1F24;' +
      'background:' + rgba(aksen, 0.10) + ';-webkit-backdrop-filter:blur(1.5px);backdrop-filter:blur(1.5px);' +
      'display:flex;align-items:center;justify-content:center;padding:20px;font:14px/1.5 "Segoe UI",system-ui,-apple-system,sans-serif}' +
      '#lisensi-layar .kotak{width:100%;max-width:320px;box-sizing:border-box;padding:18px 16px 14px;border-radius:12px;' +
      'background:rgba(255,255,255,.66);-webkit-backdrop-filter:blur(12px);backdrop-filter:blur(12px);border:1px solid ' + rgba(aksen, 0.18) + ';' +
      'box-shadow:0 2px 4px ' + rgba(aksen, 0.12) + ',0 14px 32px -8px ' + rgba(aksen, 0.38) + '}' +
      '#lisensi-layar .ikon{width:40px;height:40px;border-radius:10px;display:flex;align-items:center;justify-content:center;' +
      'color:' + aksen + ';background:' + rgba(aksen, 0.12) + '}' +
      '#lisensi-layar h1{font-size:17px;font-weight:700;margin:12px 0 4px}' +
      '#lisensi-layar p{margin:0 0 12px;font-size:12.5px;color:#4A5160;line-height:1.5}' +
      '#lisensi-layar label{display:block;font-size:11.5px;font-weight:600;color:#4A5160}' +
      '#lisensi-layar input{display:block;width:100%;box-sizing:border-box;margin-top:4px;height:38px;padding:0 11px;color:#1B1F24;' +
      'font:14px Consolas,"Cascadia Mono",monospace;letter-spacing:1.5px;text-transform:uppercase;' +
      'background:rgba(255,255,255,.55);border:1.5px solid ' + rgba(aksen, 0.55) + ';border-radius:8px;outline:none}' +
      '#lisensi-layar input::placeholder{color:#7A8290;letter-spacing:1px}' +
      '#lisensi-layar input:focus{border-color:' + aksen + ';background:rgba(255,255,255,.8);box-shadow:0 0 0 3px ' + rgba(aksen, 0.18) + '}' +
      '#lisensi-layar.salah input{border-color:#C43A50;box-shadow:0 0 0 3px rgba(196,58,80,.18)}' +
      '#lisensi-layar button{margin-top:12px;width:100%;min-height:38px;padding:8px;font:inherit;font-size:13.5px;font-weight:600;color:#fff;' +
      'background:' + aksen + ';border:0;border-radius:8px;cursor:pointer}' +
      '#lisensi-layar button:hover{filter:brightness(.92)}' +
      '#lisensi-layar button[disabled]{opacity:.6;cursor:default}' +
      '#lisensi-layar .pesan{min-height:18px;margin-top:9px;font-size:12px;line-height:1.45;color:#C43A50}';
    (doc.head || doc.documentElement).appendChild(s);
  }

  // inert: isi panel di belakang lapisan tidak bisa dicapai dengan Tab selama terkunci.
  function aturInert(on) {
    if (!doc.body) return;
    Array.prototype.forEach.call(doc.body.children, function (el) {
      if (el.id === 'lisensi-layar') return;
      if (on) { if (!el.hasAttribute('inert')) { el.setAttribute('inert', ''); el.setAttribute('data-lisensi-inert', ''); } }
      else if (el.hasAttribute('data-lisensi-inert')) { el.removeAttribute('inert'); el.removeAttribute('data-lisensi-inert'); }
    });
  }
  function kunciLayar() {
    pasangGaya();
    if (!/\blisensi-kunci\b/.test(doc.documentElement.className)) doc.documentElement.className += ' lisensi-kunci';
    saatSiap(function () { if (/\blisensi-kunci\b/.test(doc.documentElement.className)) aturInert(true); });
  }
  function bukaLayar() {
    doc.documentElement.className = doc.documentElement.className.replace(/\s*lisensi-kunci/g, '');
    aturInert(false);
    var el = doc.getElementById('lisensi-layar');
    if (el) el.parentNode.removeChild(el);
  }

  function saatSiap(fn) {
    if (doc.readyState === 'loading') doc.addEventListener('DOMContentLoaded', fn); else fn();
  }

  function tampilkanForm(produk, pesanAwal) {
    return new Promise(function (resolve) {
      kunciLayar();
      saatSiap(function () {
        var lama = doc.getElementById('lisensi-layar');
        if (lama) lama.parentNode.removeChild(lama);

        var layar = doc.createElement('div');
        layar.id = 'lisensi-layar';
        layar.setAttribute('role', 'dialog');
        layar.setAttribute('aria-modal', 'true');
        layar.setAttribute('aria-labelledby', 'lisensi-judul');
        layar.innerHTML =
          '<form class="kotak" autocomplete="off">' +
          '<div class="ikon" aria-hidden="true"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
          '<circle cx="8" cy="15" r="4"/><path d="M11 12l9-9"/><path d="M17 6l3 3"/><path d="M15 8l2 2"/></svg></div>' +
          '<h1 id="lisensi-judul"></h1><p>Masukkan kode lisensi Anda. Kode hanya perlu dimasukkan sekali di perangkat ini.</p>' +
          '<label for="lisensi-kode">Kode lisensi</label>' +
          '<input id="lisensi-kode" name="kode" placeholder="XXXX-XXXX-XXXX-XXXX" maxlength="40" spellcheck="false" autocomplete="off">' +
          '<button type="submit">Aktifkan</button><div class="pesan" role="alert"></div></form>';
        layar.querySelector('h1').textContent = 'Aktivasi ' + (NAMA[produk] || produk);
        var form = layar.querySelector('form'), input = form.querySelector('input[name=kode]'),
            tombol = form.querySelector('button'), pesan = form.querySelector('.pesan');
        pesan.textContent = pesanAwal || '';
        function tandaiSalah(on) { layar.className = on ? 'salah' : ''; if (on) input.setAttribute('aria-invalid', 'true'); else input.removeAttribute('aria-invalid'); }
        tandaiSalah(!!pesanAwal);
        input.addEventListener('input', function () { tandaiSalah(false); });
        doc.body.appendChild(layar);
        aturInert(true);
        input.focus();

        form.addEventListener('submit', function (ev) {
          ev.preventDefault();
          var kode = input.value.trim();
          if (!kode) { pesan.textContent = 'Kode belum diisi.'; tandaiSalah(true); return; }
          tombol.disabled = true; tombol.textContent = 'Memeriksa…'; pesan.textContent = ''; tandaiSalah(false);
          panggil({ aksi: 'aktivasi', kode: kode, produk: produk, device: idPerangkat() })
            .then(function (res) {
              if (res && res.ok && res.token) {
                simpan('lisensi.token.' + produk, res.token);
                simpan('lisensi.ok.' + produk, String(Date.now()));
                bukaLayar();
                resolve(true);
              } else {
                pesan.textContent = (res && res.pesan) || 'Aktivasi gagal.'; tandaiSalah(true);
              }
            })
            .catch(function () { pesan.textContent = 'Tidak bisa terhubung ke server lisensi. Periksa internet.'; })
            .then(function () { tombol.disabled = false; tombol.textContent = 'Aktifkan'; });
        });
      });
    });
  }

  /* ---------- alur utama ---------- */
  function cekServer(produk, token) {
    return panggil({ aksi: 'cek', token: token, device: idPerangkat() }).then(function (res) {
      if (res && res.ok) { simpan('lisensi.ok.' + produk, String(Date.now())); return 'ok'; }
      if (res && res.cabut) { simpan('lisensi.token.' + produk, null); return res.pesan || 'Lisensi tidak berlaku.'; }
      throw new Error('jawaban tidak dikenal');
    });
  }

  /** Promise yang selesai setelah lisensi produk ini sah. */
  function pastikan(produk) {
    if (sedangMenunggu[produk]) return sedangMenunggu[produk];
    var token = ambil('lisensi.token.' + produk);
    var okTerakhir = Number(ambil('lisensi.ok.' + produk) || 0);
    var umur = Date.now() - okTerakhir;
    var janji;

    if (!token) {
      janji = tampilkanForm(produk);
    } else if (umur < CEK_ULANG_MS) {
      // jalur cepat: langsung buka, lalu cek diam-diam di latar belakang
      janji = Promise.resolve(true);
      cekServer(produk, token).then(function (h) {
        if (h !== 'ok') tampilkanForm(produk, h);
      }).catch(function () { /* offline: biarkan */ });
    } else {
      kunciLayar();
      janji = cekServer(produk, token).then(function (h) {
        if (h === 'ok') { bukaLayar(); return true; }
        return tampilkanForm(produk, h);
      }).catch(function () {
        if (umur < OFFLINE_MAKS_MS) { bukaLayar(); return true; }
        return tampilkanForm(produk, 'Perlu internet untuk memeriksa lisensi.');
      });
    }
    sedangMenunggu[produk] = janji;
    return janji;
  }

  global.Lisensi = { pastikan: pastikan, idPerangkat: idPerangkat };

  // Mulai otomatis bila tag <script> punya data-produk
  var tag = doc.currentScript || (function () { var t = doc.getElementsByTagName('script'); return t[t.length - 1]; })();
  var produkOtomatis = tag && tag.getAttribute('data-produk');
  var aksenTag = tag && tag.getAttribute('data-aksen');
  aksen = /^#[0-9a-f]{3}([0-9a-f]{3})?$/i.test(aksenTag || '') ? aksenTag : (AKSEN[produkOtomatis] || aksen);
  if (produkOtomatis) pastikan(produkOtomatis);
})(this);
