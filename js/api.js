/* api.js — Mesin Klien gas-scale-turbo2 + gas-instant-ux-pro:
 * API (POST text/plain, retry, reqId idempotency, _sesudah, Perf),
 * Data (SWR 30 dtk, dedupe, write epoch, batcher per tik, prefetch niat, sessionStorage),
 * Sesi (login 1 panggilan, F5 0 menunggu), Router instan (skeleton tunda 90 ms, segarkanDiam),
 * serta utilitas kompresi foto Canvas & ekspor CSV/Excel.
 */

window.AdmCore = (function () {
  'use strict';

  var CFG = window.CONFIG || {};
  var IS_DEMO = !CFG.GAS_API_URL || CFG.GAS_API_URL.indexOf('https://script.google.com/macros/s/') !== 0;

  function debounce(fn, ms) {
    var t;
    return function () {
      var a = arguments, s = this;
      clearTimeout(t);
      t = setTimeout(function () { fn.apply(s, a); }, ms);
    };
  }

  function jeda(ms) { return new Promise(function (ok) { setTimeout(ok, ms); }); }

  function hashData(d) {
    var s = JSON.stringify(d || null), h = 5381;
    for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
    return h;
  }

  function esc(v) {
    return String(v === undefined || v === null ? '' : v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  /* ---------- Bilah progres atas & Toast ---------- */
  var Muat = {
    n: 0,
    mulai: function () {
      this.n++;
      var el = document.getElementById('progres-bar');
      if (el) { el.classList.remove('selesai'); el.classList.add('aktif'); }
    },
    selesai: function () {
      this.n = Math.max(0, this.n - 1);
      if (this.n === 0) {
        var el = document.getElementById('progres-bar');
        if (el) {
          el.classList.remove('aktif');
          el.classList.add('selesai');
          setTimeout(function () { el.classList.remove('selesai'); }, 260);
        }
      }
    }
  };

  function toast(pesan, tipe) {
    var root = document.getElementById('toast-root');
    if (!root) return;
    var div = document.createElement('div');
    div.className = 'toast toast-' + (tipe || 'ok');
    div.textContent = pesan;
    root.appendChild(div);
    setTimeout(function () { div.style.opacity = '0'; setTimeout(function () { div.remove(); }, 200); }, 3200);
  }

  /* ---------- Daftar aksi baca (boleh retry & batch) ---------- */
  var BACA = {};
  'auth.boot dash.data presensi.hari presensi.rekap siswa.list inventaris.list kalender.list pengaturan.get user.list guru.list kelas.list migrasi.pindai'
    .split(/\s+/).forEach(function (a) { if (a) BACA[a] = 1; });

  function ApiError(code, message, fields) {
    this.code = code || 'SERVER';
    this.message = message || 'Terjadi kesalahan.';
    this.fields = fields || null;
  }
  ApiError.prototype = Object.create(Error.prototype);

  /* ---------- Telemetri Perf (Prinsip 0 gas-instant-ux-pro) ---------- */
  var Perf = {
    log: [],
    catat: function (aksi, totalMs, serverMs, cached) {
      this.log.push({ aksi: aksi, total: totalMs, server: serverMs || 0, net: Math.max(0, totalMs - (serverMs || 0)), cached: !!cached });
      if (this.log.length > 40) this.log.shift();
    }
  };

  /* ---------- Klien API (CORS-safe POST text/plain + retry + idempotency reqId) ---------- */
  var API = {
    token: '',
    putus: false,
    lastMs: 0,
    versiServer: '',
    isDemo: function () { return IS_DEMO; },
    panggil: function (action, payload, o) {
      o = o || {};
      var self = this;
      var t0 = performance.now();
      var p = Object.assign({}, payload || {});
      if (o.sesudah) p._sesudah = o.sesudah;
      // Idempotensi tulis: kirim _reqId unik untuk setiap panggilan tulis baru
      if (!BACA[action] && action !== 'batch' && action !== 'auth.login' && !p._reqId) {
        p._reqId = 'r_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
      }
      var req = { action: action, token: this.token, payload: p };
      if (!o.diam) Muat.mulai();

      return this._kirim(req, o, 0).then(function (res) {
        if (!o.diam) Muat.selesai();
        var totalMs = Math.round(performance.now() - t0);
        Perf.catat(action, totalMs, res.ms, res.cached);
        if (res.tokenBaru) { self.token = res.tokenBaru; Sesi.simpanToken(res.tokenBaru); }
        if (res.ms != null) self.lastMs = res.ms;
        if (res.v) self.versiServer = res.v;
        if (!res.ok) {
          var er = res.error || {};
          if (er.code === 'AUTH_REQUIRED' && action !== 'auth.login') Sesi.berakhir(er.message);
          throw new ApiError(er.code, er.message, er.fields);
        }
        if (!BACA[action] && action !== 'batch') {
          Data.setelahTulis(o.sesudah, res.sesudah);
        }
        return o.lengkap ? res : res.data;
      }, function (err) {
        if (!o.diam) Muat.selesai();
        throw err instanceof ApiError ? err : new ApiError('JARINGAN', (err && err.message) || 'Koneksi ke server gagal.');
      });
    },
    _kirim: function (req, o, coba) {
      var self = this;
      if (IS_DEMO) {
        return window.DEMO_SERVER.handle(req);
      }
      var ctrl = window.AbortController ? new AbortController() : null;
      var batasMs = o.batasMs || (BACA[req.action] ? 25000 : 60000);
      var timer = setTimeout(function () { if (ctrl) ctrl.abort(); }, batasMs);
      var bolehUlang = BACA[req.action] || req.action === 'batch';

      return fetch(CFG.GAS_API_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' }, // WAJIB text/plain agar bebas CORS preflight
        body: JSON.stringify(req),
        redirect: 'follow',
        signal: ctrl ? ctrl.signal : undefined
      }).then(function (r) {
        clearTimeout(timer);
        if (!r.ok) throw new Error('HTTP ' + r.status);
        return r.text();
      }).then(function (txt) {
        try { return JSON.parse(txt); }
        catch (e) { throw new Error('Respons server bukan JSON. Pastikan URL /exec dan akses "Siapa saja" sudah benar.'); }
      }).then(function (res) {
        self.putus = false;
        if (!res.ok && res.error && res.error.code === 'SERVER_BUSY' && coba < 2) {
          return jeda(700 * (coba + 1)).then(function () { return self._kirim(req, o, coba + 1); });
        }
        return res;
      }, function (err) {
        clearTimeout(timer);
        if (bolehUlang && coba < 2) {
          return jeda(600 * (coba + 1)).then(function () { return self._kirim(req, o, coba + 1); });
        }
        self.putus = true;
        var msg = (err && err.name === 'AbortError')
          ? 'Server tidak merespons (batas waktu habis). Coba lagi.'
          : (!navigator.onLine ? 'Perangkat sedang offline. Periksa koneksi internet.' : 'Tidak dapat terhubung ke server GAS.');
        throw new ApiError('JARINGAN', msg);
      });
    },
    hangatkan: function (lingkup) {
      if (IS_DEMO) return;
      try {
        var k = 'warm_' + lingkup;
        var t = Number(sessionStorage.getItem(k) || 0);
        if (Date.now() - t < 240000) return;
        sessionStorage.setItem(k, String(Date.now()));
        fetch(CFG.GAS_API_URL + '?w=' + encodeURIComponent(lingkup), { mode: 'no-cors' }).catch(function () { });
      } catch (e) { }
    }
  };

  /* ---------- Lapisan Data: SWR 30 dtk + dedupe + write epoch + batcher + prefetch ---------- */
  var Data = {
    c: {},
    inflight: {},
    epoch: 0,
    dipakai: {},
    antre: null,
    SEGAR: 30000,
    kunci: function (a, p) { return a + '|' + JSON.stringify(p || {}); },
    ambil: function (a, p, o) {
      o = o || {};
      var k = this.kunci(a, p);
      var e = this.c[k];
      var segar = o.ttl == null ? this.SEGAR : o.ttl;
      this.dipakai[k] = 1;
      if (e && !o.paksa && !e.tulis) {
        if (e.basi || Date.now() - e.t > segar) {
          this._jaringan(a, p, k, true);
        }
        return Promise.resolve(e.d);
      }
      var pReq = o.paksa ? Object.assign({ _fresh: true }, p || {}) : (p || {});
      return this._jaringan(a, pReq, k, false);
    },
    _jaringan: function (a, p, k, latar) {
      var self = this;
      var ep = this.epoch;
      if (this.inflight[k]) return this.inflight[k];
      var pr = this._antre(a, p, latar).then(function (d) {
        delete self.inflight[k];
        if (ep !== self.epoch && latar) return d;
        var lama = self.c[k];
        var h = hashData(d);
        self.c[k] = { d: d, t: Date.now(), h: h };
        self.simpanSesi();
        if (latar && lama && lama.h !== h && self.dipakai[k]) {
          Router.segarkanDiam();
        }
        return d;
      }, function (er) {
        delete self.inflight[k];
        if (latar) return null;
        throw er;
      });
      this.inflight[k] = pr;
      return pr;
    },
    _antre: function (a, p, diam) {
      var self = this;
      return new Promise(function (ok, gagal) {
        if (!self.antre) {
          self.antre = [];
          setTimeout(function () { self._kirimAntre(); }, 0);
        }
        self.antre.push({ a: a, p: p, ok: ok, gagal: gagal, diam: diam });
      });
    },
    _kirimAntre: function () {
      var q = this.antre;
      this.antre = null;
      while (q && q.length) {
        var paket = q.splice(0, 10);
        if (paket.length === 1) {
          var j = paket[0];
          API.panggil(j.a, j.p, { diam: j.diam }).then(j.ok, j.gagal);
          continue;
        }
        (function (pk) {
          API.panggil('batch', {
            calls: pk.map(function (it) { return { action: it.a, payload: it.p }; })
          }, { diam: pk.every(function (it) { return it.diam; }) }).then(function (hasil) {
            pk.forEach(function (it, idx) {
              var r = (hasil && hasil[idx]) || {};
              if (r.tokenBaru) { API.token = r.tokenBaru; Sesi.simpanToken(r.tokenBaru); }
              if (r.ok) it.ok(r.data);
              else {
                if (r.error && r.error.code === 'AUTH_REQUIRED') Sesi.berakhir(r.error.message);
                it.gagal(new ApiError((r.error || {}).code, (r.error || {}).message));
              }
            });
          }, function (er) {
            pk.forEach(function (it) { it.gagal(er); });
          });
        })(paket);
      }
    },
    setelahTulis: function (minta, hasil) {
      this.epoch++;
      var c = this.c, self = this;
      Object.keys(c).forEach(function (k) { c[k].basi = true; c[k].tulis = true; });
      (hasil || []).forEach(function (r, i) {
        var q = minta && minta[i];
        if (r && r.ok && q) {
          self.c[self.kunci(q[0], q[1])] = { d: r.data, t: Date.now(), h: hashData(r.data) };
        }
      });
      this.simpanSesi();
    },
    hapusSemua: function () {
      this.c = {};
      this.inflight = {};
      this.epoch++;
      try { if (Sesi.uid) sessionStorage.removeItem('swr_' + Sesi.uid); } catch (e) { }
    },
    prefetch: function (daftar, segera) {
      var self = this;
      var run = function () {
        (daftar || []).forEach(function (x) {
          var k = self.kunci(x[0], x[1] || {});
          if (!self.c[k] && !self.inflight[k]) self._jaringan(x[0], x[1] || {}, k, true);
        });
      };
      if (segera) run();
      else if (window.requestIdleCallback) window.requestIdleCallback(run, { timeout: 2200 });
      else setTimeout(run, 800);
    },
    simpanSesi: debounce(function () {
      if (!Sesi.uid) return;
      try {
        var o = {};
        Object.keys(Data.c).sort(function (a, b) { return Data.c[b].t - Data.c[a].t; }).slice(0, 30)
          .forEach(function (k) { o[k] = Data.c[k]; });
        sessionStorage.setItem('swr_' + Sesi.uid, JSON.stringify(o));
      } catch (e) { }
    }, 900),
    pulihkanSesi: function () {
      if (!Sesi.uid) return;
      try {
        var o = JSON.parse(sessionStorage.getItem('swr_' + Sesi.uid) || '{}');
        Object.keys(o).forEach(function (k) { o[k].basi = true; Data.c[k] = o[k]; });
      } catch (e) { }
    }
  };

  /* ---------- Manajemen Sesi (Login 1 panggilan + F5 0 menunggu) ---------- */
  var Sesi = {
    uid: '',
    me: null,
    boot: null,
    onBerakhir: null,
    muat: function () {
      try {
        var tok = sessionStorage.getItem('adm_tok') || '';
        var me = JSON.parse(sessionStorage.getItem('adm_me') || 'null');
        if (tok && me) {
          API.token = tok;
          this.me = me;
          this.uid = me.id || me.username || 'u';
          return true;
        }
      } catch (e) { }
      return false;
    },
    simpan: function (tok, me) {
      API.token = tok;
      this.me = me;
      this.uid = (me && (me.id || me.username)) || 'u';
      try {
        sessionStorage.setItem('adm_tok', tok);
        sessionStorage.setItem('adm_me', JSON.stringify(me));
      } catch (e) { }
    },
    simpanToken: function (tok) {
      API.token = tok;
      try { sessionStorage.setItem('adm_tok', tok); } catch (e) { }
    },
    terapkanBoot: function (b) {
      this.boot = b;
      if (b && b.me) {
        this.me = b.me;
        this.uid = b.me.id || b.me.username || this.uid;
      }
      try { if (this.uid) sessionStorage.setItem('boot_' + this.uid, JSON.stringify(b)); } catch (e) { }
    },
    bootTersimpan: function () {
      if (!this.uid) return null;
      try { return JSON.parse(sessionStorage.getItem('boot_' + this.uid) || 'null'); } catch (e) { return null; }
    },
    hapus: function () {
      Data.hapusSemua();
      try {
        if (this.uid) sessionStorage.removeItem('boot_' + this.uid);
        sessionStorage.removeItem('adm_tok');
        sessionStorage.removeItem('adm_me');
      } catch (e) { }
      API.token = '';
      this.me = null;
      this.boot = null;
      this.uid = '';
      Router.bersihkanState();
    },
    berakhir: function (pesan) {
      this.hapus();
      toast(pesan || 'Sesi Anda telah berakhir. Silakan masuk kembali.', 'warn');
      if (typeof this.onBerakhir === 'function') this.onBerakhir();
    }
  };

  /* ---------- Router Instan (Skeleton Tunda 90ms, seq guard, segarkanDiam, HST) ---------- */
  var Halaman = {};
  var HST = {};
  var Router = {
    seq: 0,
    aktif: '',
    onGanti: null,
    daftar: function (id, def) { Halaman[id] = def; },
    ambilHalaman: function (id) { return Halaman[id]; },
    state: function (id, def) {
      if (!HST[id]) HST[id] = Object.assign({}, def || {});
      return HST[id];
    },
    bersihkanState: function () { HST = {}; },
    ruteSaatIni: function () {
      var h = (location.hash || '#/dashboard').replace(/^#\/?/, '').split('?')[0];
      return Halaman[h] ? h : 'dashboard';
    },
    navigasi: function (id) {
      if (location.hash === '#/' + id) this.tampilkan();
      else location.hash = '#/' + id;
    },
    tampilkan: function (opts) {
      opts = opts || {};
      var id = this.ruteSaatIni();
      var def = Halaman[id];
      if (!def) return;
      // Cek izin menu berdasarkan peran (Pengaturan khusus ADMIN_OPERATOR utama)
      if (id === 'pengaturan' && Sesi.me && Sesi.me.peran !== 'ADMIN_OPERATOR') {
        location.hash = '#/dashboard';
        return;
      }

      this.aktif = id;
      var mySeq = ++this.seq;
      var isiEl = document.getElementById('isi');
      if (!isiEl) return;

      Data.dipakai = {};
      if (typeof this.onGanti === 'function') this.onGanti(id, def);

      var skelTimer = null;
      if (opts.redup) {
        isiEl.classList.add('memuat-ulang');
      } else if (!opts.diam) {
        skelTimer = setTimeout(function () {
          if (mySeq === Router.seq) {
            isiEl.innerHTML = buatSkeleton(def.kerangka || 'tabel');
          }
        }, 90);
      }

      var frag = document.createElement('div');
      frag.className = 'isi-hal';
      var afterList = [];
      var ctx = {
        id: id,
        el: frag,
        st: this.state(id, def.stateAwal || {}),
        basi: function () { return mySeq !== Router.seq; },
        nanti: function (fn) { afterList.push(fn); },
        on: function (ev, sel, fn) {
          frag.addEventListener(ev, function (e) {
            var target = e.target.closest ? e.target.closest(sel) : null;
            if (target && frag.contains(target)) fn(e, target);
          });
        }
      };

      var scrollY = window.scrollY;
      Promise.resolve().then(function () { return def.render(ctx); }).then(function () {
        clearTimeout(skelTimer);
        if (ctx.basi()) return;
        isiEl.classList.remove('memuat-ulang');
        isiEl.innerHTML = '';
        isiEl.appendChild(frag);
        if (opts.diam) window.scrollTo(0, scrollY);
        afterList.forEach(function (fn) { try { fn(frag); } catch (e) { console.error(e); } });
      }, function (err) {
        clearTimeout(skelTimer);
        if (ctx.basi()) return;
        isiEl.classList.remove('memuat-ulang');
        isiEl.innerHTML =
          '<div class="empty-state">' +
            window.IKON('alert-triangle', 'ico-lg') +
            '<h3>Gagal memuat halaman</h3>' +
            '<p>' + esc((err && err.message) || 'Terjadi kesalahan jaringan.') + '</p>' +
            '<button class="btn btn-primary" type="button" id="btn-coba-lagi">Coba Lagi</button>' +
          '</div>';
        var b = document.getElementById('btn-coba-lagi');
        if (b) b.onclick = function () { Router.muatUlang(true); };
      });
    },
    segarkanDiam: debounce(function () {
      if (Router.aktif) Router.tampilkan({ diam: true });
    }, 120),
    muatUlang: function (paksa) {
      if (paksa) {
        Object.keys(Data.c).forEach(function (k) { Data.c[k].basi = true; Data.c[k].tulis = true; });
      }
      this.tampilkan({ redup: true });
    }
  };

  function buatSkeleton(jenis) {
    if (jenis === 'dashboard') {
      return '<div class="isi-hal">' +
        '<div class="kpi-grid">' + Array(4).fill('<div class="card"><div class="skel" style="height:82px"></div></div>').join('') + '</div>' +
        '<div class="grid-dash-mid"><div class="card"><div class="skel" style="height:170px"></div></div><div class="card"><div class="skel" style="height:170px"></div></div></div>' +
        '<div class="grid-dash-bot"><div class="card"><div class="skel" style="height:190px"></div></div><div class="card"><div class="skel" style="height:190px"></div></div></div>' +
      '</div>';
    }
    return '<div class="isi-hal"><div class="card"><div class="skel" style="height:42px;margin-bottom:14px"></div>' +
      Array(5).fill('<div class="skel" style="height:36px;margin-bottom:8px"></div>').join('') + '</div></div>';
  }

  /* Prefetch niat: kursor masuk / sentuh / fokus pada tautan menu */
  var niatTerakhir = {};
  ['mouseover', 'touchstart', 'focusin'].forEach(function (ev) {
    document.addEventListener(ev, function (e) {
      var a = e.target && e.target.closest ? e.target.closest('a[href^="#/"]') : null;
      if (!a || !Sesi.me) return;
      var id = a.getAttribute('href').slice(2).split(/[?\/]/)[0];
      var d = Halaman[id];
      if (!d || !d.muat || Date.now() - (niatTerakhir[id] || 0) < 30000) return;
      niatTerakhir[id] = Date.now();
      Data.prefetch(d.muat(Router.state(id, d.stateAwal || {})), true);
    }, { passive: true });
  });

  /* ---------- Utilitas Kompresi Gambar (< 250 KB) & Ekspor Excel/CSV ---------- */
  function kompresGambar(file, maxLebar, kualitas) {
    maxLebar = maxLebar || 800;
    kualitas = kualitas || 0.75;
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('Gagal membaca berkas gambar.')); };
      reader.onload = function (ev) {
        var img = new Image();
        img.onerror = function () { reject(new Error('Format gambar tidak didukung.')); };
        img.onload = function () {
          var w = img.width, h = img.height;
          if (w > maxLebar) { h = Math.round(h * (maxLebar / w)); w = maxLebar; }
          var canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          canvas.getContext('2d').drawImage(img, 0, 0, w, h);
          var out = canvas.toDataURL('image/jpeg', kualitas);
          resolve(out);
        };
        img.src = ev.target.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function eksporCSV(namaFile, headers, rows) {
    var sel = function (v) {
      var s = String(v === undefined || v === null ? '' : v);
      return '"' + s.replace(/"/g, '""') + '"';
    };
    var lines = [headers.map(sel).join(',')].concat(rows.map(function (r) { return r.map(sel).join(','); }));
    var blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = namaFile.endsWith('.csv') ? namaFile : (namaFile + '.csv');
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 300);
  }

  function kompresLogo(file, maxSisi) {
    maxSisi = maxSisi || 180;
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('Gagal membaca berkas logo.')); };
      reader.onload = function (ev) {
        var img = new Image();
        img.onerror = function () { reject(new Error('Format logo tidak didukung.')); };
        img.onload = function () {
          var w = img.width, h = img.height;
          if (w > maxSisi || h > maxSisi) {
            var r = Math.min(maxSisi / w, maxSisi / h);
            w = Math.max(1, Math.round(w * r));
            h = Math.max(1, Math.round(h * r));
          }
          var canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          canvas.getContext('2d').drawImage(img, 0, 0, w, h);
          var png = canvas.toDataURL('image/png');
          // Jika PNG melebihi ~36 KB, fallback ke JPEG 0.85 agar muat di sel Sheets & cetak cepat
          resolve(png.length <= 42000 ? png : canvas.toDataURL('image/jpeg', 0.85));
        };
        img.src = ev.target.result;
      };
      reader.readAsDataURL(file);
    });
  }

  return {
    API: API,
    Data: Data,
    Sesi: Sesi,
    Router: Router,
    Perf: Perf,
    Q: function (a, p, o) { return Data.ambil(a, p, o); },
    T: function (a, p, o) { return API.panggil(a, p, o); },
    toast: toast,
    esc: esc,
    debounce: debounce,
    hashData: hashData,
    kompresGambar: kompresGambar,
    kompresLogo: kompresLogo,
    eksporCSV: eksporCSV
  };
})();
