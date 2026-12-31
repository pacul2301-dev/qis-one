/* ============================================================================
 * demo.js — mode demo: backend ASLI dijalankan di browser di atas simulator GAS.
 * Data contoh dimuat dari demo/benih.js (dibuat lewat aksi API asli). Jam demo
 * mengikuti tanggal data itu, lalu disimpan di browser pengunjung. Tidak ada server.
 * ========================================================================== */
(function (W) {
  'use strict';
  var KUNCI = 'qis_demo_db_v4', SANDI = 'Demo2026', env, inst, t = null;
  var AKUN = [['direksi', 'Direksi'], ['mgr.prod', 'Manager Produksi'], ['mgr.scm', 'Manager SCM'], ['mgr.fin', 'Manager Finance'], ['mgr.hr', 'Manager HR'], ['staf.sales', 'Staf Sales'], ['staf.ppic', 'Staf PPIC'], ['staf.fin', 'Staf Finance'], ['staf.hr', 'Staf HR'], ['staf.ga', 'Staf Umum (GA)'], ['operator', 'Operator Produksi'], ['inspektor', 'Inspektor QC'], ['admin', 'Super Admin']];
  /* Jam demo: tanggal mengikuti data contoh (gaji, buku besar, dan hari libur terikat ke bulannya), jam mengikuti
     jam asli. Setelah dibuka pertama kali, hari berjalan maju seperti biasa. */
  var DAsli = W.Date, selisih = 0;
  function tglAsli() { return new DAsli(DAsli.now() + 7 * 36e5).toISOString().slice(0, 10); }
  function pasangJam(ms) {
    selisih = ms; if (W.Date !== DAsli) return; var D2 = function () { if (!(this instanceof D2)) return new DAsli(DAsli.now() + selisih).toString(); if (!arguments.length) return new DAsli(DAsli.now() + selisih); return new (Function.prototype.bind.apply(DAsli, [null].concat(Array.prototype.slice.call(arguments))))(); };
    D2.now = function () { return DAsli.now() + selisih; }; D2.UTC = DAsli.UTC; D2.parse = DAsli.parse; D2.prototype = DAsli.prototype; W.Date = D2;
  }
  function simpan() { clearTimeout(t); t = setTimeout(function () { try { var S = env.S, k = Object.assign({}, S, { ss: {}, jamDemo: selisih }); Object.keys(S.ss).forEach(function (i) { if (!/^(\d{4}-\d{2}-\d{2}|ARSIP_\d{4})_/.test(S.ss[i].nama)) k.ss[i] = S.ss[i]; }); localStorage.setItem(KUNCI, JSON.stringify(k)); } catch (e) { console.warn('Demo: penyimpanan browser penuh. Perubahan tetap ada sampai tab ditutup.'); } }, 500); }
  function post(req) { inst.reset(); return JSON.parse(inst.doPost({ postData: { contents: JSON.stringify(req) } }).getContent()); }
  W.DemoServer = {
    AKUN: AKUN, SANDI: SANDI,
    siap: function () {
      var S = null; try { S = JSON.parse(localStorage.getItem(KUNCI) || 'null'); } catch (e) { } var muat = S || W.DEMO_BENIH ? Promise.resolve() : W.CC.muatSkrip('demo/benih.js?v=' + (W.CC.CFG.VERSI || '1'));
      return muat.then(function () {
        var baru = !S; if (baru) { S = JSON.parse(JSON.stringify(W.DEMO_BENIH.S)); S.jamDemo = Math.round((new DAsli(W.DEMO_BENIH.acuan + 'T12:00:00Z') - new DAsli(tglAsli() + 'T12:00:00Z')) / 864e5) * 864e5; if (S.jamDemo > 0) S.jamDemo = 0; if (DAsli.now() + S.jamDemo < W.DEMO_BENIH.kini) S.jamDemo = W.DEMO_BENIH.kini - DAsli.now(); } pasangJam(S.jamDemo || 0); env = W.GasSim.buatLingkungan({ keadaan: S, urlFetch: function () { return { code: 503, body: '{"reason":"Mode demo: layanan luar tidak tersambung"}' }; } }); inst = W.DemoBackend(Object.assign({}, env.G, { global: {}, Date: W.Date })); if (baru) simpan();
      });
    },
    kirim: function (req) { return new Promise(function (ok) { setTimeout(function () { var r; try { r = post(req); } catch (e) { console.error(e); r = { ok: false, error: { code: 'SERVER', message: e.message } }; } if (req.action !== 'batch' && !/\.(list|get|data|cek)$/.test(req.action)) simpan(); ok(r); }, 60 + Math.random() * 60); }); },
    reset: function () { clearTimeout(t); try { localStorage.removeItem(KUNCI); } catch (e) { } }
  };
})(window);
