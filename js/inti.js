/* ============================================================================
 * inti.js — alat bantu, klien API, lapisan data SWR, sesi, router, kerja latar,
 * dan antrean offline. Halaman tidak pernah memanggil fetch langsung.
 * ========================================================================== */
(function (W, D) {
  'use strict';
  var CFG = W.CONFIG || {}; CFG.VERSI = '2.1.0';

  /* ---------- 1. Alat bantu ---------- */
  var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var BLNP = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var ESC = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  var fN = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 3 }), fR = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 0 }), f1 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 1 }), f2 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 2 });
  var U = {
    e: function (s) { return s === null || s === undefined ? '' : String(s).replace(/[&<>"']/g, function (c) { return ESC[c]; }); },
    qs: function (s, r) { return (r || D).querySelector(s); },
    qsa: function (s, r) { return Array.prototype.slice.call((r || D).querySelectorAll(s)); },
    n: function (v) { return fN.format(Number(v) || 0); },
    rp: function (v, mu) { return (mu && mu !== 'IDR' ? mu + ' ' + f2.format(Number(v) || 0) : (v < 0 ? '−' : '') + 'Rp ' + fR.format(Math.abs(Number(v) || 0))); },
    rpR: function (v) { v = Number(v) || 0; var a = Math.abs(v), t = v < 0 ? '−' : ''; return t + 'Rp ' + (a >= 1e12 ? f2.format(a / 1e12) + ' T' : a >= 1e9 ? f2.format(a / 1e9) + ' M' : a >= 1e6 ? f1.format(a / 1e6) + ' jt' : a >= 1e3 ? f1.format(a / 1e3) + ' rb' : fR.format(a)); },
    ringkas: function (v) { v = Number(v) || 0; var a = Math.abs(v), t = v < 0 ? '−' : ''; return t + (a >= 1e9 ? f1.format(a / 1e9) + ' M' : a >= 1e6 ? f1.format(a / 1e6) + ' jt' : a >= 1e4 ? f1.format(a / 1e3) + ' rb' : f1.format(a)); },
    pct: function (v) { return v === null || v === undefined || v === '' ? '–' : f1.format(v) + '%'; },
    tgl: function (t) { t = String(t || ''); return /^\d{4}-\d{2}-\d{2}/.test(t) ? +t.slice(8, 10) + ' ' + BLN[+t.slice(5, 7) - 1] + ' ' + t.slice(0, 4) : t || '–'; },
    tglJam: function (t) { t = String(t || ''); return t.length > 10 ? U.tgl(t) + ', ' + t.slice(11, 16) : U.tgl(t); },
    bln: function (b) { b = String(b || ''); return /^\d{4}-\d{2}$/.test(b) ? BLN[+b.slice(5) - 1] + ' ' + b.slice(2, 4) : b; },
    hari: function (n) { var d = new Date(Date.now() + 7 * 36e5 + (n || 0) * 864e5); return d.toISOString().slice(0, 10); },
    tambah: function (t, n) { var d = new Date(t + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); },
    selisih: function (a, b) { return Math.round((new Date(String(b).slice(0, 10) + 'T12:00:00Z') - new Date(String(a).slice(0, 10) + 'T12:00:00Z')) / 864e5); },
    lalu: function (t) { var n = U.selisih(t, U.hari()); return n <= 0 ? 'Hari ini' : n === 1 ? 'Kemarin' : n + ' hari lalu'; },
    bulan: function (b, n) { var y = +b.slice(0, 4), m = +b.slice(5, 7) - 1 + (n || 0), d = new Date(Date.UTC(y, m, 15)); return d.toISOString().slice(0, 7); },
    blnP: function (b) { b = String(b || ''); return /^\d{4}-\d{2}/.test(b) ? BLNP[+b.slice(5, 7) - 1] + ' ' + b.slice(0, 4) : b; },
    jam: function (m) { m = Math.round(Number(m) || 0); return m ? (m >= 60 ? Math.floor(m / 60) + ' jam' + (m % 60 ? ' ' + m % 60 + ' mnt' : '') : m + ' mnt') : '–'; },
    angka: function (s) { if (typeof s === 'number') return s; s = String(s || '').replace(/[^\d.,-]/g, ''); if (s.indexOf(',') > -1) s = s.replace(/\./g, '').replace(',', '.'); else if (/\.\d{3}(\.|$)/.test(s)) s = s.replace(/\./g, ''); return parseFloat(s) || 0; },
    inisial: function (n) { var p = String(n || '?').trim().split(/\s+/); return ((p[0] || '?')[0] + (p[1] ? p[1][0] : '')).toUpperCase(); },
    acak: function () { return (W.crypto && crypto.randomUUID) ? crypto.randomUUID() : 'k' + Date.now().toString(36) + Math.random().toString(36).slice(2, 12); },
    obj: function (x) { if (!x || !x.k) return Array.isArray(x) ? x : []; if (x.__o) return x.__o; var o = x.r.map(function (r) { var a = {}; for (var i = 0; i < x.k.length; i++) a[x.k[i]] = r[i]; return a; }); Object.defineProperty(x, '__o', { value: o, enumerable: false, configurable: true }); return o; },
    peta: function (a, k) { var m = {}; a.forEach(function (r) { m[r[k]] = r; }); return m; },
    debounce: function (fn, ms) { var t; return function () { var a = arguments, s = this; clearTimeout(t); t = setTimeout(function () { fn.apply(s, a); }, ms); }; },
    gambar: function (u) { return String(u || ''); },
    jeda: function (ms) { return new Promise(function (ok) { setTimeout(ok, ms); }); },
    hp: function () { return W.innerWidth < 720; },
    unduh: function (blob, nama) { var a = D.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nama; D.body.appendChild(a); a.click(); a.remove(); setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000); }
  };
  function ik(n, c) { return '<svg class="ik' + (c ? ' ' + c : '') + '" aria-hidden="true"><use href="#i-' + n + '"/></svg>'; }

  /* Simpanan peramban yang tidak pernah melempar galat (mode privat, pratinjau, dll.) */
  function Simpanan(nama) { var mem = {}; var s = null; try { s = W[nama]; s.setItem('__uji', '1'); s.removeItem('__uji'); } catch (e) { s = null; } return { get: function (k) { try { return s ? s.getItem(k) : mem[k] === undefined ? null : mem[k]; } catch (e) { return null; } }, set: function (k, v) { try { if (s) s.setItem(k, v); else mem[k] = v; return true; } catch (e) { return false; } }, del: function (k) { try { if (s) s.removeItem(k); delete mem[k]; } catch (e) { } }, kunci: function () { try { return s ? Object.keys(s) : Object.keys(mem); } catch (e) { return []; } } }; }
  var LS = Simpanan('localStorage'), SS = Simpanan('sessionStorage');

  /* ---------- 2. Klien API ---------- */
  function ApiError(code, message, fields) { this.code = code || 'SERVER'; this.message = message || 'Terjadi kesalahan.'; this.fields = fields || null; }
  ApiError.prototype = Object.create(Error.prototype);
  function basi() { return new ApiError('AUTH_REQUIRED', 'Sesi sudah berganti.'); }                                   /* UI.toast mengabaikan pesan ini */
  var API = {
    token: '', demo: false, putus: false, ms: 0, jumlah: 0,
    dev: function () { var d = LS.get('qis_dev'); if (!d) { d = U.acak(); LS.set('qis_dev', d); } return d; },
    panggil: function (action, payload, o) {
      o = o || {}; var self = this, gen = Sesi.gen, req = { action: action, token: this.token, dev: this.dev(), payload: Object.assign({}, payload || {}) };
      if (o.sesudah) req.payload._sesudah = o.sesudah; if (o.tulis) req.payload._kunci = o.kunci || U.acak();
      if (!o.diam) Muat.mulai();
      return this._kirim(req, o, 0).then(function (res) {
        if (!o.diam) Muat.selesai(); if (gen !== Sesi.gen) throw basi();                                   /* akun sudah berganti: jawaban lama dibuang */
        if (!res.ok && res.error && res.error.code === 'AUTH_REQUIRED' && Sesi.ada && req.token !== self.token) return self.panggil(action, payload, Object.assign({}, o, { kunci: req.payload._kunci }));   /* token baru saja diganti */
        if (res.tokenBaru && req.token === self.token) { self.token = res.tokenBaru; Sesi.simpanToken(res.tokenBaru); } if (res.ms != null) self.ms = res.ms; if (res.nq > 0) kuras();
        if (!res.ok) { var er = res.error || {}; if (er.code === 'AUTH_REQUIRED' && Sesi.ada) Sesi.berakhir(er.message); if (er.code === 'GANTI_SANDI') W.CC.paksaGantiSandi && W.CC.paksaGantiSandi(); throw new ApiError(er.code, er.message, er.fields); }
        if (o.tulis && action !== 'notif.kuras' && action !== 'laporan.ekspor') Data.setelahTulis(action, o.sesudah, res.sesudah); return o.lengkap ? res : res.data;
      }, function (err) { if (!o.diam) Muat.selesai(); if (gen !== Sesi.gen) throw basi(); throw err instanceof ApiError ? err : new ApiError('JARINGAN', (err && err.message) || 'Koneksi gagal.'); });
    },
    _kirim: function (req, o, coba) {
      var self = this; this.jumlah++; if (this.demo && W.DemoServer) return W.DemoServer.kirim(req);
      if (navigator.onLine === false) { self.putus = true; return Promise.reject(new ApiError('JARINGAN', 'Tidak ada koneksi internet.')); }
      var ctrl = W.AbortController ? new AbortController() : null, batas = setTimeout(function () { if (ctrl) ctrl.abort(); }, o.batasMs || 60000);
      return fetch(CFG.GAS_API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(req), redirect: 'follow', signal: ctrl ? ctrl.signal : undefined })
        .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); }).then(function (t) { try { return JSON.parse(t); } catch (e) { throw new Error('Server membalas tidak valid. Periksa URL /exec dan akses "Siapa saja".'); } })
        .then(function (res) { clearTimeout(batas); self.putus = false; if (!res.ok && res.error && res.error.code === 'SERVER_BUSY' && coba < 3) return U.jeda(700 * (coba + 1)).then(function () { return self._kirim(req, o, coba + 1); }); return res; },
          function (err) { clearTimeout(batas); if (coba < 2) return U.jeda(700 * (coba + 1)).then(function () { return self._kirim(req, o, coba + 1); }); self.putus = true; throw new ApiError('JARINGAN', err && err.name === 'AbortError' ? 'Server tidak merespons. Coba lagi.' : 'Tidak dapat terhubung ke server.'); });
    },                                                                 /* tulis aman diulang karena membawa _kunci yang sama */
    hangatkan: function (l) { if (this.demo) return; var k = 'warm_' + l; if (Date.now() - (+SS.get(k) || 0) < 240000) return; SS.set(k, Date.now()); try { fetch(CFG.GAS_API_URL + '?w=' + l, { mode: 'no-cors' }).catch(function () { }); } catch (e) { } }
  };
  var kuras = U.debounce(function () { API.panggil('notif.kuras', {}, { diam: true, tulis: true }).catch(function () { }); }, 1500);
  var Muat = { n: 0, mulai: function () { this.n++; D.documentElement.classList.add('memuat'); }, selesai: function () { this.n = Math.max(0, this.n - 1); if (!this.n) D.documentElement.classList.remove('memuat'); } };

  /* ---------- 3. Lapisan data: tampil dari cache dulu, segarkan di latar ---------- */
  function hashData(d) { var s = JSON.stringify(d), h = 5381; for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return h; }
  var Data = {
    c: {}, jalan: {}, epoch: 0, antre: null, SEGAR: 30000, dipakai: {},
    kunci: function (a, p) { return a + '|' + JSON.stringify(p || {}); },
    intip: function (a, p) { var e = this.c[this.kunci(a, p)]; return e && !e.tulis ? e : null; },
    ambil: function (a, p, o) {
      o = o || {}; var k = this.kunci(a, p), e = this.c[k]; this.dipakai[k] = 1;
      if (e && !o.paksa && !e.tulis) { if (e.basi || Date.now() - e.t > (o.ttl == null ? this.SEGAR : o.ttl)) this._jaringan(a, p, k, true); return Promise.resolve(e.d); } return this._jaringan(a, p, k, false);
    },
    _jaringan: function (a, p, k, latar) {
      var self = this, ep = this.epoch; if (this.jalan[k] && this.jalan[k].ep === ep) return this.jalan[k].pr;
      var pr = this._antre(a, p, latar).then(function (d) {
        if (self.jalan[k] && self.jalan[k].ep === ep) delete self.jalan[k]; if (ep !== self.epoch) { if (latar) return d; }
        var lama = self.c[k], h = hashData(d); if (ep === self.epoch || !lama || lama.tulis) self.c[k] = { d: d, t: Date.now(), h: h, a: a, p: p, tulis: ep !== self.epoch }; self.simpan();
        if (latar && lama && lama.h !== h && self.dipakai[k]) Router.segarkanDiam(); return d;
      }, function (er) { if (self.jalan[k] && self.jalan[k].ep === ep) delete self.jalan[k]; if (latar) return null; throw er; }); this.jalan[k] = { pr: pr, ep: ep }; return pr;
    },
    _antre: function (a, p, diam) { var self = this; return new Promise(function (ok, gagal) { if (!self.antre) { self.antre = []; setTimeout(function () { self._kirimAntre(); }, 0); } self.antre.push({ a: a, p: p, ok: ok, gagal: gagal, diam: diam }); }); },
    _kirimAntre: function () {                                         /* semua baca pada tik yang sama → satu 'batch' */
      var q = this.antre; this.antre = null; while (q && q.length) {
        var paket = q.splice(0, 10); if (paket.length === 1) { API.panggil(paket[0].a, paket[0].p, { diam: paket[0].diam }).then(paket[0].ok, paket[0].gagal); continue; }
        (function (paket) { var tk = API.token; API.panggil('batch', { calls: paket.map(function (j) { return { action: j.a, payload: j.p }; }) }, { diam: paket.every(function (j) { return j.diam; }) }).then(function (h) { paket.forEach(function (j, i) { var r = h[i] || {}; if (r.tokenBaru && tk === API.token) { API.token = r.tokenBaru; Sesi.simpanToken(r.tokenBaru); } if (r.ok) j.ok(r.data); else { if (r.error && r.error.code === 'AUTH_REQUIRED') { if (Sesi.ada && tk !== API.token) return Data._antre(j.a, j.p, j.diam).then(j.ok, j.gagal); Sesi.berakhir(r.error.message); } j.gagal(new ApiError((r.error || {}).code, (r.error || {}).message)); } }); }, function (er) { paket.forEach(function (j) { j.gagal(er); }); }); })(paket);
      }
    },
    /* Setelah menulis: hasil _sesudah langsung mengisi cache. Data modul yang sama wajib diambil baru;
       data lain ditandai basi (tampil dulu, disegarkan di latar dalam satu batch). */
    setelahTulis: function (aksi, minta, hasil) {
      this.epoch++; var c = this.c, self = this, modul = String(aksi || '').split('.')[0]; Object.keys(c).forEach(function (k) { c[k].basi = true; if (k.split('.')[0] === modul) c[k].tulis = true; });
      (hasil || []).forEach(function (r, i) { var q = (r && r.q) || (minta && minta[i]); if (r && r.ok && q) self.taruh(q[0], q[1], r.data); });
      setTimeout(function () { Object.keys(c).filter(function (k) { return c[k].basi && c[k].a && c[k].a !== 'cari.global' && c[k].a !== 'berkas.ambil'; }).sort(function (a, b) { return c[b].t - c[a].t; }).slice(0, 10).forEach(function (k) { self._jaringan(c[k].a, c[k].p, k, true); }); }, 60);
    },
    taruh: function (a, p, d) { this.c[this.kunci(a, p)] = { d: d, t: Date.now(), h: hashData(d), a: a, p: p || {} }; this.simpan(); },
    basikan: function () { var c = this.c; Object.keys(c).forEach(function (k) { c[k].basi = true; }); },
    /* Ubah cache sementara (optimistic). Mengembalikan fungsi pembatal. */
    optimis: function (a, p, ubah) { var k = this.kunci(a, p), e = this.c[k]; if (!e) return function () { }; var lama = e.d, baru = ubah(JSON.parse(JSON.stringify(e.d))); e.d = baru; e.h = 0; return function () { var x = Data.c[k]; if (x && x.d === baru) { x.d = lama; x.h = hashData(lama); } }; },
    hapusSemua: function () { this.c = {}; this.jalan = {}; this.epoch++; SS.kunci().filter(function (k) { return k.indexOf('qis_swr') === 0; }).forEach(SS.del); },
    prefetch: function (daftar, segera) { var self = this, f = function () { if (!Sesi.ada) return; daftar.forEach(function (x) { var k = self.kunci(x[0], x[1]), e = self.c[k]; if ((!e || e.tulis) && !(self.jalan[k] && self.jalan[k].ep === self.epoch)) self._jaringan(x[0], x[1] || {}, k, true); }); }; if (segera) f(); else if (W.requestIdleCallback) requestIdleCallback(f, { timeout: 2500 }); else setTimeout(f, 700); },
    simpan: U.debounce(function () { if (!Sesi.ada) return; var c = Data.c, o = {}, n = 0; Object.keys(c).filter(function (k) { return c[k].a && c[k].a !== 'berkas.ambil' && !c[k].tulis; }).sort(function (a, b) { return c[b].t - c[a].t; }).some(function (k) { var s = JSON.stringify(c[k].d); if (s.length > 600000) return false; n += s.length; if (n > 2500000) return true; o[k] = { d: c[k].d, t: c[k].t, h: c[k].h, a: c[k].a, p: c[k].p }; return false; }); SS.set('qis_swr_' + Sesi.uid, JSON.stringify(o)); var pb = c['pabrik.data|{}']; if (pb && Sesi.ingat) LS.set('qis_pabrik_' + Sesi.uid, JSON.stringify(pb)); }, 900),
    pulihkan: function () { try { var o = JSON.parse(SS.get('qis_swr_' + Sesi.uid) || '{}'); Object.keys(o).forEach(function (k) { o[k].basi = true; if (!Data.c[k]) Data.c[k] = o[k]; }); var pb = JSON.parse(LS.get('qis_pabrik_' + Sesi.uid) || 'null'); if (pb && !Data.c['pabrik.data|{}']) { pb.basi = true; Data.c['pabrik.data|{}'] = pb; } } catch (e) { } }
  };
  function Q(a, p, o) { return Data.ambil(a, p || {}, o); }
  function T(a, p, o) { return API.panggil(a, p, Object.assign({ tulis: true }, o || {})); }

  /* Kerja latar: layar berubah seketika, server menyusul. Gagal → dikembalikan & diberi tahu. */
  var Kerja = {
    n: 0, dengar: null,
    kirim: function (o) {
      var self = this, uid = Sesi.uid, daftarBatal = [].concat(o.optimis ? o.optimis() || [] : []), batal = daftarBatal.length ? function () { daftarBatal.forEach(function (b) { if (typeof b === 'function') b(); }); } : null, kunci = U.acak(); this.n++; this._kabari(); if (batal) Router.segarkanDiam(true);
      var coba = function () {
        return Promise.resolve(typeof o.isi === 'function' ? o.isi() : o.isi).then(function (isi) { if (uid !== Sesi.uid) throw basi(); return T(o.aksi, isi, { sesudah: o.sesudah, kunci: kunci, diam: true, lengkap: true }); }).then(function (res) { self.n--; self._kabari(); Router.segarkanDiam(true); if (o.sukses) { var s = typeof o.sukses === 'function' ? o.sukses(res.data) : o.sukses; if (s) W.CC.UI.toast(s.teks || s, 'sukses', s); } return res.data; },
          function (er) { if (er.code === 'JARINGAN' && !o.tanpaUlang) { self.n--; self._kabari(); return new Promise(function (ok, gagal) { W.CC.UI.toast((o.judul || 'Perubahan') + ' belum terkirim. ' + er.message, 'peringatan', { tetap: true, tombol: 'Coba lagi', klik: function () { self.n++; self._kabari(); coba().then(ok, gagal); }, tutup: function () { if (batal) batal(); Router.segarkanDiam(true); gagal(er); } }); }); }
            self.n--; self._kabari(); if (batal) { batal(); Router.segarkanDiam(true); } if (o.gagal && o.gagal(er) === true) throw er; if (er.code !== 'AUTH_REQUIRED') W.CC.UI.toast(er.message, 'bahaya', { tetap: true }); throw er; });
      }; var pr = coba(); pr.catch(function () { }); return pr;
    },
    _kabari: function () { D.documentElement.classList.toggle('menyimpan', this.n > 0); if (this.dengar) this.dengar(this.n); }
  };
  W.addEventListener('beforeunload', function (e) { if (Kerja.n > 0) { e.preventDefault(); e.returnValue = ''; } });

  /* ---------- 4. Sesi ---------- */
  var Sesi = {
    ada: false, gen: 0, uid: '', me: null, hak: {}, kon: {}, badge: {}, ingat: false, dept: {},
    _g: function () { return this.ingat ? LS : SS; },
    simpanToken: function (t) { this._g().set('qis_token', t); },
    simpan: function (token, ingat) { if (!this.ada) this.gen++; this.ingat = !!ingat; API.token = token; this.simpanToken(token); this.ada = true; },
    muat: function () { var t = SS.get('qis_token'); this.ingat = false; if (!t) { t = LS.get('qis_token'); this.ingat = !!t; } if (!t) return false; API.token = t; this.ada = true; return true; },
    terapkan: function (b) { if (this.uid && this.uid !== b.me.id) D.querySelectorAll('.toast').forEach(function (t) { t.remove(); }); this.google = b.google || ''; this.setup = b.perluSetup || ''; this.me = b.me; this.uid = b.me.id; this.hak = b.hak; this.kon = b.kon; this.badge = b.badge; this.dept = b.dept; this._g().set('qis_boot', JSON.stringify(b)); },
    bootLama: function () { try { return JSON.parse(this._g().get('qis_boot') || 'null'); } catch (e) { return null; } },
    boleh: function (f, h) { var x = this.hak[f] || ''; return (h || 'L').split('').some(function (c) { return x.indexOf(c) > -1; }); },
    hapus: function () { this.gen++; Data.hapusSemua(); var id = this.uid; [LS, SS].forEach(function (s) { s.del('qis_token'); s.del('qis_boot'); }); LS.del('qis_pabrik_' + id); this.ada = false; this.me = null; this.hak = {}; API.token = ''; W.CC.St = {}; },
    berakhir: function (m) { if (!this.ada) return; this.hapus(); W.CC.masukLagi(m || 'Sesi berakhir. Silakan masuk lagi.'); },
    daftarKon: function (k) { return String(this.kon[k] || '').split('\n').map(function (b) { return b.split('|').map(function (x) { return x.trim(); }); }).filter(function (b) { return b[0]; }); }
  };

  /* ---------- 5. Data rujukan (nama item, vendor, customer, …) ---------- */
  var Ref = {
    _s: null, m: {}, x: {},
    pasang: function (k, rows, pk) { this.x[k] = { a: rows, p: U.peta(rows, pk) }; },   /* sumber tambahan milik satu halaman (aset, akun) */
    muat: function () { var e = Data.c['ref.semua|{}']; if (!e || this._s === e.d) return; this._s = e.d; var m = {}, pk = { item: 'Item_ID', vendor: 'Vendor_ID', customer: 'Customer_ID', mesin: 'Mesin_ID', gudang: 'Gudang_ID', cost_center: 'Cost_Center_ID', project: 'Project_ID', user: 'User_ID', karyawan: 'Employee_ID' }; Object.keys(pk).forEach(function (k) { var a = U.obj(e.d[k]); m[k] = { a: a, p: U.peta(a, pk[k]) }; }); this.m = m; },
    semua: function (k) { this.muat(); var s = this.m[k] || this.x[k]; return s ? s.a : []; },
    get: function (k, id) { this.muat(); var s = this.m[k] || this.x[k]; return (s && s.p[id]) || null; },
    nama: function (k, id) { if (!id) return ''; var r = this.get(k, id); if (!r) return id; return k === 'item' ? r.Nama_Item : k === 'vendor' ? r.Nama_Vendor : k === 'customer' ? r.Nama_Customer : k === 'mesin' ? r.Kode_Mesin : k === 'gudang' ? r.Nama_Gudang : k === 'cost_center' ? r.Nama : k === 'project' ? r.No_Project : k === 'user' ? r.Nama_Lengkap : k === 'aset' ? r.Kode_Aset + ' — ' + r.Nama_Aset : k === 'akun' ? r.Kode_Akun + ' ' + r.Nama_Akun : r.Nama || id; },
    kode: function (id) { var r = this.get('item', id); return r ? r.Kode_Item : id || ''; },
    item: function (id) { var r = this.get('item', id); return r ? r.Kode_Item + ' — ' + r.Nama_Item : id || ''; }
  };

  /* ---------- 6. Router instan ---------- */
  var Hal = {}, Router = {
    seq: 0, kini: null, el: null,
    urai: function () { var h = location.hash.replace(/^#\/?/, ''), q = {}, i = h.indexOf('?'), p = (i > -1 ? h.slice(0, i) : h).split('/').map(decodeURIComponent); if (i > -1) new URLSearchParams(h.slice(i + 1)).forEach(function (v, k) { q[k] = v; }); return { id: p[0] || '', sub: p[1] || '', q: q, hash: location.hash }; },
    ke: function (h, ganti) { if (location.hash === h) return this.tampilkan(); if (ganti) { history.replaceState(null, '', h); this.tampilkan(); } else location.hash = h; },
    kembali: function (cadangan) { if (this.sebelum) history.back(); else this.ke(cadangan); },
    ukur: function (r) { var d = Hal[r.id]; if (!d) return null; var v = r.sub && d.rinci ? d.rinci : d; return v; },
    tampilkan: function (diam) {
      if (!this.el) return; var r = this.urai(), self = this; if (!r.id) return this.ke(W.CC.beranda(), true); var d = Hal[r.id], v = d ? (r.sub === 'baru' && d.baru ? d.baru : r.sub === 'ubah' && d.baru ? d.baru : r.sub && d.rinci ? d.rinci : d) : null, seq = ++this.seq;
      if (!v || (d.fitur && ![].concat(d.fitur).some(function (f) { return Sesi.boleh(f, d.baru && r.sub === 'baru' ? 'T' : d.baru && r.sub === 'ubah' ? 'TU' : 'L'); }))) { this.el.innerHTML = W.CC.UI.kosong('lock', d ? 'Tidak ada akses' : 'Halaman tidak ditemukan', d ? 'Menu ini tidak tersedia untuk peran Anda.' : 'Periksa alamatnya atau kembali ke dashboard.', '<a class="tb utama" href="' + W.CC.beranda() + '">Ke Dashboard</a>'); this.kini = null; return; }
      var ctx = { el: null, q: r.q, id: r.sub, hal: r.id, v: v, seq: seq, basi: function () { return seq !== self.seq; } }, butuh = (v.muat ? v.muat(r.q, r.sub) : []), pindah = !this.kini || this.kini.hash !== r.hash; if (!v.tanpaRef) butuh = [['ref.semua', {}]].concat(butuh);
      if (pindah && this.kini) this.sebelum = this.kini.hash; this.kini = { hash: r.hash, v: v, ctx: ctx }; D.title = (typeof v.judul === 'function' ? v.judul(r) : v.judul || 'QIS ONE') + ' · QIS ONE'; if (W.CC.Kerangka) W.CC.Kerangka.tandai(r.id); if (pindah) { W.CC.UI.tutupLaci(); Data.dipakai = {}; }
      var gambar = function (h) { if (ctx.basi()) return; if (!v.tanpaRef) h = h.slice(1); var el = D.createElement('div'); el.className = 'hal' + (pindah ? ' masuk' : ''); ctx.el = el; el._ctx = ctx; el._aksi = v.aksi || {}; try { el.innerHTML = v.gambar.apply(v, [ctx].concat(h)); if (v.form) el.classList.add('isian'); } catch (e) { console.error(e); el.innerHTML = W.CC.UI.kosong('error', 'Halaman gagal ditampilkan', e.message, '<button class="tb" onclick="location.reload()">Muat ulang</button>'); } self.el.replaceChildren(el); if (v.pasang) v.pasang.apply(v, [ctx].concat(h)); if (pindah) W.scrollTo(0, 0); };
      var siap = butuh.map(function (x) { return Data.intip(x[0], x[1]); }); if (siap.every(Boolean)) { gambar(siap.map(function (e) { return e.d; })); butuh.forEach(function (x) { Q(x[0], x[1], { ttl: v.ttl }); }); return; }
      if (pindah || !diam) this.el.innerHTML = '<div class="hal"><div class="kepala"><h1>' + U.e(typeof v.judul === 'function' ? v.judul(r) : v.judul || '') + '</h1></div>' + W.CC.UI.kerangka(v.kerangka) + '</div>';
      Promise.all(butuh.map(function (x) { return Q(x[0], x[1], { ttl: v.ttl }); })).then(gambar, function (er) { if (ctx.basi() || er.code === 'AUTH_REQUIRED') return; self.el.innerHTML = '<div class="hal">' + W.CC.UI.kosong(er.code === 'JARINGAN' ? 'cloud_off' : 'error', er.code === 'JARINGAN' ? 'Tidak ada koneksi' : 'Data gagal dimuat', er.message, '<button class="tb utama" data-g="ulang">Coba lagi</button>') + '</div>'; });
    },
    /* Gambar ulang tanpa kedip: gulir, fokus, dan isian pencarian tetap */
    segarkanDiam: function (segera) { var self = this; clearTimeout(this._t); this._t = setTimeout(function () { var k = self.kini; if (!k || !k.ctx.el || k.v.form || W.CC.UI.adaModal()) { self.tunda = !!k && !k.v.form; return; } var y = W.scrollY, a = D.activeElement, id = a && a.id && k.ctx.el.contains(a) ? a.id : '', s = id && a.selectionStart; self.tampilkan(true); W.scrollTo(0, y); if (id) { var b = D.getElementById(id); if (b) { b.focus({ preventScroll: true }); try { if (s != null) b.setSelectionRange(s, s); } catch (e) { } } } }, segera ? 0 : 120); }
  };
  W.addEventListener('hashchange', function () { Router.tampilkan(); });

  /* Klik terdelegasi: tombol [data-a] mencari penangan di wadah terdekat (_aksi) */
  D.addEventListener('click', function (e) {
    var g = e.target.closest('[data-g="ulang"]'); if (g) { Router.tampilkan(); return; }
    var b = e.target.closest('[data-a]'); if (!b || b.disabled) return; var n = b.getAttribute('data-a'), w = b; while (w && !(w._aksi && w._aksi[n])) w = w.parentElement; if (!w) return; if (b.tagName === 'A' || b.type === 'submit') e.preventDefault(); w._aksi[n].call(w._aksi, b, w._ctx || {}, e);
  });
  ['change', 'input'].forEach(function (ev) { D.addEventListener(ev, function (e) { var b = e.target.closest && e.target.closest('[data-' + ev + ']'); if (!b) return; var n = b.getAttribute('data-' + ev), w = b; while (w && !(w._aksi && w._aksi[n])) w = w.parentElement; if (w) w._aksi[n].call(w._aksi, b, w._ctx || {}, e); }); });
  /* Baris/tautan bisa diklik: [data-ke="#/…"] */
  D.addEventListener('click', function (e) { var r = e.target.closest('[data-ke]'); if (!r || e.target.closest('a,button,input,select,label')) return; Router.ke(r.getAttribute('data-ke')); });
  D.addEventListener('keydown', function (e) { if (e.key === 'Enter' && e.target.matches && e.target.matches('[data-ke]')) Router.ke(e.target.getAttribute('data-ke')); });
  /* Niat: kursor/jari mendekat → ambil data lebih dulu */
  var niat = {}; ['mouseover', 'touchstart', 'focusin'].forEach(function (ev) { D.addEventListener(ev, function (e) {
    if (!Sesi.ada || !e.target.closest) return; var a = e.target.closest('a[href^="#/"],[data-ke]'); if (!a) return; var h = a.getAttribute('data-ke') || a.getAttribute('href'), x = Date.now(); if (x - (niat[h] || 0) < 20000) return; niat[h] = x;
    var i = h.indexOf('?'), p = (i > -1 ? h.slice(2, i) : h.slice(2)).split('/'), d = Hal[p[0]], q = {}; if (!d) return; if (i > -1) new URLSearchParams(h.slice(i + 1)).forEach(function (v, k) { q[k] = v; }); var v = p[1] === 'baru' && d.baru ? d.baru : p[1] && d.rinci ? d.rinci : d; if (v.muat) setTimeout(function () { Data.prefetch(v.muat(q, p[1] ? decodeURIComponent(p[1]) : ''), true); }, ev === 'mouseover' ? 40 : 0);
  }, { passive: true }); });

  /* ---------- 7. Antrean offline (IndexedDB) untuk laporan lantai pabrik ---------- */
  var Antre = {
    _db: null, mem: [], sibuk: false, dengar: null,
    buka: function () { var self = this; if (this._db) return Promise.resolve(this._db); return new Promise(function (ok) { try { var r = indexedDB.open('qis_antrean', 1); r.onupgradeneeded = function () { r.result.createObjectStore('a', { keyPath: 'id' }); }; r.onsuccess = function () { self._db = r.result; ok(self._db); }; r.onerror = function () { ok(null); }; } catch (e) { ok(null); } }); },
    _tx: function (mode, f) { var self = this; return this.buka().then(function (db) { if (!db) return f(null); return new Promise(function (ok, no) { var t = db.transaction('a', mode), h = f(t.objectStore('a')); t.oncomplete = function () { ok(h && h.result !== undefined ? h.result : h); }; t.onerror = function () { no(t.error); }; }); }); },
    semua: function () { var self = this; return this._tx('readonly', function (s) { return s ? s.getAll() : self.mem; }).then(function (a) { return (a || []).filter(function (x) { return x.uid === Sesi.uid; }).sort(function (x, y) { return x.waktu - y.waktu; }); }); },
    tambah: function (o) { var self = this; o.id = o.id || U.acak(); o.uid = Sesi.uid; o.waktu = Date.now(); return this._tx('readwrite', function (s) { if (s) s.put(o); else self.mem.push(o); }).then(function () { self._kabari(); self.kuras(); return o.id; }); },
    ubah: function (o) { return this._tx('readwrite', function (s) { if (s) s.put(o); }); },
    buang: function (id) { var self = this; return this._tx('readwrite', function (s) { if (s) s.delete(id); else self.mem = self.mem.filter(function (x) { return x.id !== id; }); }).then(function () { self._kabari(); }); },
    _kabari: function () { var self = this; this.semua().then(function (a) { self.n = a.length; if (self.dengar) self.dengar(a); }); },
    kuras: function () {
      var self = this; if (this.sibuk || !Sesi.ada || (navigator.onLine === false && !API.demo)) return; this.sibuk = true;
      this.semua().then(function (a) { a = a.filter(function (x) { return !x.galat; }); return a.reduce(function (p, x) { return p.then(function () { return self._satu(x); }); }, Promise.resolve()); }).catch(function () { }).then(function () { self.sibuk = false; self._kabari(); });
    },
    _satu: function (x) {
      var self = this, foto = Promise.resolve(); if (x.uid !== Sesi.uid) return Promise.reject(basi()); if (x.foto && x.foto.length) foto = x.foto.reduce(function (p, f, i) { return p.then(function () { if (f.id) return; return T('berkas.unggah', { nama: f.nama, mime: f.mime, b64: f.b64, fitur: x.fitur || 'produksi' }, { diam: true, kunci: x.id + '-f' + i }).then(function (r) { x.foto[i] = { id: r.id, nama: r.nama }; return self.ubah(x); }); }); }, Promise.resolve());
      return foto.then(function () { if (x.uid !== Sesi.uid) throw basi(); var isi = Object.assign({}, x.isi, { kunci: x.id, waktu: x.waktu }); if (x.foto) isi.foto = x.foto; return T(x.aksi, isi, { diam: true, kunci: x.id, sesudah: x.sesudah || [['pabrik.data', {}]] }); }).then(function () { return self.buang(x.id).then(function () { Router.segarkanDiam(); }); }, function (er) { if (er.code === 'JARINGAN' || er.code === 'SERVER_BUSY' || er.code === 'AUTH_REQUIRED') throw er; x.galat = er.message; return self.ubah(x).then(function () { W.CC.UI.toast('Laporan ditolak server: ' + er.message, 'bahaya', { tetap: true }); }); });
    }
  };
  W.addEventListener('online', function () { D.documentElement.classList.remove('offline'); Antre.kuras(); Data.basikan(); Router.segarkanDiam(); }); W.addEventListener('offline', function () { D.documentElement.classList.add('offline'); });
  setInterval(function () { if (Antre.n > 0) Antre.kuras(); }, 30000);

  /* Polling adaptif: hanya saat tab terlihat. Versi data berubah → halaman disegarkan diam-diam. */
  var gerak = Date.now(), cekT = 0, versiData = ''; ['pointerdown', 'keydown'].forEach(function (e) { D.addEventListener(e, function () { gerak = Date.now(); }, { passive: true }); });
  function cekNotif(paksa) { if (!Sesi.ada || D.hidden || (Sesi.me && Sesi.me.gantiSandi)) return; if (!paksa && Date.now() - cekT < (Date.now() - gerak > 120000 ? 180000 : 60000)) return; cekT = Date.now(); API.panggil('notif.cek', {}, { diam: true }).then(function (b) { if (versiData && b.v !== versiData) { Data.basikan(); Router.segarkanDiam(); } versiData = b.v; Sesi.badge = b; if (W.CC.Kerangka) W.CC.Kerangka.lencana(); }).catch(function () { }); }
  setInterval(cekNotif, 15000); D.addEventListener('visibilitychange', function () { if (!D.hidden) cekNotif(true); });

  /* ---------- 8. Mode demo ---------- */
  function urlSiap() { return CFG.GAS_API_URL && !/GANTI|XXXX/.test(CFG.GAS_API_URL); }
  function modeDemo() { return /[?&]demo=1/.test(location.search) || CFG.MODE_DEMO === true || (CFG.MODE_DEMO !== false && !urlSiap()); }
  function muatSkrip(src) { return new Promise(function (ok, no) { var s = D.createElement('script'); s.src = src; s.onload = ok; s.onerror = function () { no(new Error('Gagal memuat ' + src)); }; D.head.appendChild(s); }); }
  function siapDemo() { if (!modeDemo()) return Promise.resolve(false); API.demo = true; var v = '?v=' + (CFG.VERSI || '1'); return muatSkrip('demo/gas-sim.js' + v).then(function () { return muatSkrip('demo/backend.js' + v); }).then(function () { return muatSkrip('js/demo.js' + v); }).then(function () { return W.DemoServer.siap(); }).then(function () { return true; }); }

  W.CC = { CFG: CFG, U: U, ik: ik, API: API, Data: Data, Q: Q, T: T, Kerja: Kerja, Sesi: Sesi, Ref: Ref, Hal: Hal, Router: Router, Antre: Antre, LS: LS, SS: SS, ApiError: ApiError, St: {}, cekNotif: cekNotif, siapDemo: siapDemo, modeDemo: modeDemo, muatSkrip: muatSkrip, urlSiap: urlSiap };
})(window, document);
