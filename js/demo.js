/* ============================================================================
 * demo.js — mode demo: backend ASLI dijalankan di browser di atas simulator GAS.
 * Data contoh dimuat dari demo/benih.js (dibuat lewat aksi API asli), tanggalnya
 * digeser ke hari ini, lalu disimpan di browser pengunjung. Tidak ada server.
 * ========================================================================== */
(function (W) {
  'use strict';
  var KUNCI = 'qis_demo_db_v2', SANDI = 'Demo2026', env, inst, t = null;
  var AKUN = [['direksi', 'Direksi'], ['mgr.scm', 'Manager SCM'], ['mgr.prod', 'Manager Produksi'], ['staf.sales', 'Staf Sales'], ['staf.ppic', 'Staf PPIC'], ['staf.fin', 'Staf Finance'], ['operator', 'Operator Produksi'], ['inspektor', 'Inspektor QC'], ['admin', 'Super Admin']];
  function tgl(ms) { return new Date(ms + 7 * 36e5).toISOString().slice(0, 10); }
  function geser(b) {                                                   /* majukan semua tanggal data contoh sehingga "hari ini" cocok */
    var n = Math.round((new Date(tgl(Date.now()) + 'T12:00:00Z') - new Date(b.acuan + 'T12:00:00Z')) / 864e5); if (n <= 0) return JSON.parse(JSON.stringify(b.S)); var th = b.acuan.slice(0, 4), kini = tgl(Date.now()).slice(0, 4), m = {};
    var s = JSON.stringify(b.S).replace(/\b(20\d\d-[01]\d-[0-3]\d)(?=["T \\]|$)/g, function (x) { if (m[x]) return m[x]; var d = new Date(x + 'T12:00:00Z'); if (isNaN(d)) return x; d.setUTCDate(d.getUTCDate() + n); return (m[x] = d.toISOString().slice(0, 10)); }).replace(/"__tgl":(\d+)/g, function (x, v) { return '"__tgl":' + (+v + n * 864e5); }); var S = JSON.parse(s);
    if (kini !== th) Object.keys(S.ss).forEach(function (i) { var g = S.ss[i].sheets.Budget; if (g) { var k = g.rows[0].indexOf('Tahun'); g.rows.slice(1).forEach(function (r) { r[k] = String(+r[k] + (+kini - +th)); }); } }); return S;
  }
  function simpan() { clearTimeout(t); t = setTimeout(function () { try { var S = env.S, k = Object.assign({}, S, { ss: {} }); Object.keys(S.ss).forEach(function (i) { if (!/^(\d{4}-\d{2}-\d{2}|ARSIP_\d{4})_/.test(S.ss[i].nama)) k.ss[i] = S.ss[i]; }); localStorage.setItem(KUNCI, JSON.stringify(k)); } catch (e) { console.warn('Demo: penyimpanan browser penuh. Perubahan tetap ada sampai tab ditutup.'); } }, 500); }
  function post(req) { inst.reset(); return JSON.parse(inst.doPost({ postData: { contents: JSON.stringify(req) } }).getContent()); }
  W.DemoServer = {
    AKUN: AKUN, SANDI: SANDI,
    siap: function () {
      var S = null; try { S = JSON.parse(localStorage.getItem(KUNCI) || 'null'); } catch (e) { } var muat = S || W.DEMO_BENIH ? Promise.resolve() : W.CC.muatSkrip('demo/benih.js?v=' + (W.CC.CFG.VERSI || '1'));
      return muat.then(function () {
        var baru = !S; if (baru) S = geser(W.DEMO_BENIH); env = W.GasSim.buatLingkungan({ keadaan: S, urlFetch: function () { return { code: 503, body: '{"reason":"Mode demo: layanan luar tidak tersambung"}' }; } }); inst = W.DemoBackend(Object.assign({}, env.G, { global: {}, Date: W.Date })); if (baru) simpan();
      });
    },
    kirim: function (req) { return new Promise(function (ok) { setTimeout(function () { var r; try { r = post(req); } catch (e) { console.error(e); r = { ok: false, error: { code: 'SERVER', message: e.message } }; } if (req.action !== 'batch' && !/\.(list|get|data|cek)$/.test(req.action)) simpan(); ok(r); }, 60 + Math.random() * 60); }); },
    reset: function () { clearTimeout(t); try { localStorage.removeItem(KUNCI); } catch (e) { } }
  };
})(window);
