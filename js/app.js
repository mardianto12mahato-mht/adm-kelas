/* app.js — Antarmuka Lengkap Adm Kelas v1.1.0
 * 3 Lapis Peran (Admin/Operator Utama; Guru Kelas & Guru Mapel Lapis 2),
 * Database Master Guru (Combo Box), Database Master Kelas (Combo Box),
 * Impor/Ekspor Excel (.xlsx/.xls/.csv), serta Kop Surat 3 Baris + Alamat + Upload Logo dari Laptop.
 */
(function () {
  'use strict';

  var C = window.AdmCore;
  var API = C.API, Data = C.Data, Sesi = C.Sesi, Router = C.Router;
  var Q = C.Q, T = C.T, toast = C.toast, esc = C.esc;
  var I = window.IKON;
  var XLS = window.AdmExcel;

  var NAMA_BULAN = ['', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var BULAN_SINGKAT = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

  /* ---------- Helper Peran (3 Lapis) & Kelas Aktif ---------- */
  function isOperator() { return Sesi.me && Sesi.me.peran === 'ADMIN_OPERATOR'; }
  function isEditorKelas() { return Sesi.me && (Sesi.me.peran === 'ADMIN_OPERATOR' || Sesi.me.peran === 'GURU_KELAS'); }
  function labelPeran(p) {
    if (p === 'ADMIN_OPERATOR') return 'Admin / Operator';
    if (p === 'GURU_KELAS') return 'Guru Kelas';
    return 'Guru Mapel';
  }

  function pengaturan() { return (Sesi.boot && Sesi.boot.pengaturan) || {}; }
  function masterGuru() { return (Sesi.boot && Sesi.boot.master_guru) || []; }
  function masterKelas() { return (Sesi.boot && Sesi.boot.master_kelas) || []; }

  var _kelasDipilih = '';
  function getKelasAktif() {
    if (Sesi.me && Sesi.me.peran === 'GURU_KELAS' && Sesi.me.id_kelas) return Sesi.me.id_kelas;
    if (_kelasDipilih) return _kelasDipilih;
    var saved = '';
    try { saved = sessionStorage.getItem('adm_kelas_aktif') || ''; } catch (e) { }
    var list = masterKelas();
    if (saved && list.some(function (k) { return k.id_kelas === saved; })) {
      _kelasDipilih = saved;
      return saved;
    }
    var def = (Sesi.boot && Sesi.boot.id_kelas_default) || (pengaturan().id_kelas_aktif) || (list[0] ? list[0].id_kelas : '');
    _kelasDipilih = def;
    return def;
  }

  function setKelasAktif(idK) {
    _kelasDipilih = idK || '';
    try { sessionStorage.setItem('adm_kelas_aktif', _kelasDipilih); } catch (e) { }
  }

  function infoKelasAktif() {
    var idK = getKelasAktif();
    var list = masterKelas();
    var found = list.find(function (k) { return k.id_kelas === idK; });
    var s = pengaturan();
    if (found) return found;
    return {
      id_kelas: idK,
      nama_kelas: s.nama_kelas || 'Kelas',
      nama_wali_kelas: s.nama_wali_kelas || '',
      nip_wali_kelas: s.nip_wali_kelas || ''
    };
  }

  function opsiComboGuru(selectedId, placeholder) {
    var opts = '<option value="">' + esc(placeholder || '-- Pilih dari Database Guru --') + '</option>';
    masterGuru().forEach(function (g) {
      var sel = String(g.id_guru) === String(selectedId || '') ? ' selected' : '';
      var extra = g.nip ? (' — NIP ' + g.nip) : (g.mata_pelajaran ? (' — ' + g.mata_pelajaran) : '');
      opts += '<option value="' + esc(g.id_guru) + '"' + sel + '>' + esc(g.nama_lengkap + extra) + '</option>';
    });
    return opts;
  }

  function opsiComboKelas(selectedId, includePlaceholder) {
    var opts = includePlaceholder ? '<option value="">' + esc(includePlaceholder) + '</option>' : '';
    var list = masterKelas();
    if (!list.length) {
      var s = pengaturan();
      opts += '<option value="' + esc(s.id_kelas_aktif || 'KLS-6A') + '" selected>' + esc(s.nama_kelas || 'Kelas Aktif') + '</option>';
      return opts;
    }
    list.forEach(function (k) {
      var sel = String(k.id_kelas) === String(selectedId || '') ? ' selected' : '';
      opts += '<option value="' + esc(k.id_kelas) + '"' + sel + '>' + esc(k.nama_kelas) + '</option>';
    });
    return opts;
  }

  function hariIni() {
    if (Sesi.boot && Sesi.boot.hariIni) return Sesi.boot.hariIni;
    var d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function inisial(nama) {
    var p = String(nama || 'AD').trim().split(/\s+/);
    return ((p[0] ? p[0][0] : '') + (p[1] ? p[1][0] : '')).toUpperCase() || 'AD';
  }
  function formatTglIndo(iso) {
    var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return iso || '-';
    return Number(m[3]) + ' ' + NAMA_BULAN[Number(m[2])] + ' ' + m[1];
  }
  function waLink(hp) {
    var d = String(hp || '').replace(/\D/g, '');
    if (!d) return '';
    if (d.indexOf('0') === 0) d = '62' + d.slice(1);
    return 'https://wa.me/' + d;
  }

  /* ============================================================================
   * MODAL, DRAWER & KOP SURAT 3 BARIS + ALAMAT + LOGO SEKOLAH (CETAK A4)
   * ========================================================================== */
  function bukaModal(opts) {
    var root = document.getElementById('modal-root');
    if (!root) return;
    var isDrawer = !!opts.drawer;
    root.innerHTML =
      '<div class="backdrop ' + (isDrawer ? 'drawer-mode' : '') + '" id="modal-bg">' +
        '<div class="modal ' + (isDrawer ? 'drawer' : (opts.lebar ? 'modal-lg' : '')) + '" role="dialog" aria-modal="true">' +
          '<div class="modal-head">' +
            '<div><h2>' + esc(opts.judul || '') + '</h2>' +
            (opts.sub ? '<div class="muted" style="font-size:12.5px;margin-top:2px">' + esc(opts.sub) + '</div>' : '') +
            '</div>' +
            '<div class="toolbar-grp">' + (opts.headExtra || '') +
              '<button type="button" class="btn btn-icon" id="modal-close" aria-label="Tutup">' + I('x') + '</button>' +
            '</div>' +
          '</div>' +
          '<div class="modal-body" id="modal-body">' + (opts.body || '') + '</div>' +
          (opts.foot ? '<div class="modal-foot" id="modal-foot">' + opts.foot + '</div>' : '') +
        '</div>' +
      '</div>';

    var tutup = function () { root.innerHTML = ''; document.removeEventListener('keydown', onEsc); };
    var onEsc = function (e) { if (e.key === 'Escape') tutup(); };
    document.getElementById('modal-close').onclick = tutup;
    document.getElementById('modal-bg').addEventListener('click', function (e) { if (e.target.id === 'modal-bg') tutup(); });
    document.addEventListener('keydown', onEsc);
    if (typeof opts.onMount === 'function') opts.onMount(root, tutup);
    return tutup;
  }

  function renderKopHtml(s) {
    var logoHtml = s.logo_sekolah
      ? '<div class="kop-logo"><img src="' + esc(s.logo_sekolah) + '" alt="Logo Sekolah"></div>'
      : '<div class="kop-logo placeholder">' + I('school', 'ico-lg') + '</div>';
    return '<div class="kop-surat">' +
      logoHtml +
      '<div class="kop-teks">' +
        '<div class="kab">' + esc(s.kop_kabupaten || 'PEMERINTAH KABUPATEN') + '</div>' +
        '<div class="dinas">' + esc(s.kop_dinas || 'DINAS PENDIDIKAN') + '</div>' +
        '<div class="sekolah">' + esc(s.nama_sekolah || 'NAMA SEKOLAH') + '</div>' +
        '<div class="alamat">' + esc(s.alamat_sekolah || '') + '</div>' +
      '</div>' +
    '</div>';
  }

  function bukaPratinjauCetak(judulDok, subDok, isiTabelHtml) {
    var s = pengaturan();
    var kls = infoKelasAktif();
    var waliNama = kls.nama_wali_kelas || s.nama_wali_kelas || '...........................';
    var waliNip = kls.nip_wali_kelas || s.nip_wali_kelas || '-';
    var tglCetak = (s.kota_surat || 'Nusantara') + ', ' + formatTglIndo(hariIni());

    var sheet =
      '<div class="print-sheet">' +
        renderKopHtml(s) +
        '<div class="print-judul">' +
          '<h3>' + esc(judulDok) + '</h3>' +
          '<p>' + esc(subDok) + '</p>' +
        '</div>' +
        isiTabelHtml +
        '<div class="ttd-grid">' +
          '<div class="ttd-col">' +
            '<div>Mengetahui,</div><div>Kepala Sekolah</div>' +
            '<div class="ttd-space"></div>' +
            '<div class="ttd-nama">' + esc(s.nama_kepsek || '...........................') + '</div>' +
            '<div>NIP. ' + esc(s.nip_kepsek || '-') + '</div>' +
          '</div>' +
          '<div class="ttd-col">' +
            '<div>' + esc(tglCetak) + '</div><div>Wali ' + esc(kls.nama_kelas || 'Kelas') + '</div>' +
            '<div class="ttd-space"></div>' +
            '<div class="ttd-nama">' + esc(waliNama) + '</div>' +
            '<div>NIP. ' + esc(waliNip) + '</div>' +
          '</div>' +
        '</div>' +
      '</div>';

    bukaModal({
      judul: 'Pratinjau Dokumen Resmi (A4)',
      lebar: true,
      headExtra: '<button type="button" class="btn btn-primary btn-sm" id="btn-print-now">' + I('printer', 'ico-sm') + ' Cetak / Simpan PDF</button>',
      body: sheet,
      onMount: function () {
        document.getElementById('btn-print-now').onclick = function () { window.print(); };
      }
    });
  }

  /* ============================================================================
   * 1. LAYAR LOGIN (3 LAPIS PERAN: ADMIN OPERATOR UTAMA + GURU KELAS & MAPEL)
   * ========================================================================== */
  function tampilkanLogin() {
    API.hangatkan('login');
    var app = document.getElementById('app');
    var demoBanner = API.isDemo()
      ? '<div class="demo-box">' +
          '<div><strong>Mode Demo Lokal</strong> — Uji langsung 3 peran pengguna:</div>' +
          '<div class="toolbar-grp">' +
            '<button type="button" class="btn btn-sm btn-primary" id="isi-demo-admin">Admin Operator (admin)</button>' +
            '<button type="button" class="btn btn-sm" id="isi-demo-wali">Guru Kelas (wali)</button>' +
            '<button type="button" class="btn btn-sm" id="isi-demo-mapel">Guru Mapel (mapel)</button>' +
          '</div>' +
        '</div>'
      : '';

    app.innerHTML =
      '<div class="login-page">' +
        '<div class="login-card">' +
          '<div class="login-emblem">' + I('book-open', 'ico-lg') + '</div>' +
          '<h1 class="login-title">Adm Kelas</h1>' +
          '<p class="login-sub">Sistem Administrasi Kelas Terpadu</p>' +
          '<div class="role-seg cols-3" role="tablist">' +
            '<button type="button" class="aktif" data-role-hint="ADMIN_OPERATOR">Admin / Operator</button>' +
            '<button type="button" data-role-hint="GURU_KELAS">Guru Kelas</button>' +
            '<button type="button" data-role-hint="GURU_MAPEL">Guru Mapel</button>' +
          '</div>' +
          '<form class="login-form" id="form-login" novalidate>' +
            '<div class="field">' +
              '<label for="in-user">Username / Email</label>' +
              '<div class="inp-wrap">' +
                '<span class="ico-pre">' + I('user', 'ico-sm') + '</span>' +
                '<input id="in-user" type="text" placeholder="darurat atau username Anda" autocomplete="username" required>' +
              '</div>' +
            '</div>' +
            '<div class="field">' +
              '<label for="in-pass">Sandi / PIN</label>' +
              '<div class="inp-wrap">' +
                '<span class="ico-pre">' + I('lock', 'ico-sm') + '</span>' +
                '<input id="in-pass" type="password" placeholder="Masukkan sandi atau PIN" autocomplete="current-password" required>' +
                '<button type="button" class="btn-eye" id="toggle-eye" aria-label="Tampilkan sandi">' + I('eye', 'ico-sm') + '</button>' +
              '</div>' +
            '</div>' +
            '<div id="login-err" class="field-err" style="display:none"></div>' +
            '<button type="submit" class="btn btn-primary btn-full" id="btn-login">Masuk ke Kelas ' + I('arrow-right', 'ico-sm') + '</button>' +
            '<div style="text-align:center;font-size:12.5px" class="muted">Lupa sandi? Hubungi Admin / Operator Sekolah</div>' +
          '</form>' +
          demoBanner +
        '</div>' +
        '<div class="login-tagline">Tertib administrasi, fokus mendidik.</div>' +
      '</div>';

    var segs = app.querySelectorAll('.role-seg button');
    segs.forEach(function (b) {
      b.onclick = function () {
        segs.forEach(function (x) { x.classList.remove('aktif'); });
        b.classList.add('aktif');
      };
    });

    document.getElementById('toggle-eye').onclick = function () {
      var inp = document.getElementById('in-pass');
      inp.type = inp.type === 'password' ? 'text' : 'password';
    };

    if (API.isDemo()) {
      document.getElementById('isi-demo-admin').onclick = function () {
        document.getElementById('in-user').value = 'admin';
        document.getElementById('in-pass').value = '123456';
        segs[0].click();
      };
      document.getElementById('isi-demo-wali').onclick = function () {
        document.getElementById('in-user').value = 'wali';
        document.getElementById('in-pass').value = '123456';
        segs[1].click();
      };
      document.getElementById('isi-demo-mapel').onclick = function () {
        document.getElementById('in-user').value = 'mapel';
        document.getElementById('in-pass').value = '123456';
        segs[2].click();
      };
    }

    document.getElementById('form-login').onsubmit = function (e) {
      e.preventDefault();
      var u = document.getElementById('in-user').value.trim();
      var p = document.getElementById('in-pass').value;
      var errEl = document.getElementById('login-err');
      var btn = document.getElementById('btn-login');
      errEl.style.display = 'none';
      if (!u || !p) {
        errEl.textContent = 'Username dan kata sandi wajib diisi.';
        errEl.style.display = 'block';
        return;
      }

      btn.disabled = true;
      btn.textContent = 'Memverifikasi sesi...';
      Data.hapusSemua();
      setKelasAktif('');

      T('auth.login', { username: u, password: p }, {
        lengkap: true,
        sesudah: [['auth.boot', {}], ['dash.data', {}]]
      }).then(function (res) {
        Sesi.simpan(res.data.token, res.data.me);
        var bootRes = res.sesudah && res.sesudah[0];
        if (bootRes && bootRes.ok) {
          Sesi.terapkanBoot(bootRes.data);
          pasangShell();
          toast('Selamat datang, ' + res.data.me.nama + ' (' + labelPeran(res.data.me.peran) + ')!', 'ok');
          return;
        }
        return API.panggil('auth.boot', {}).then(function (b) {
          Sesi.terapkanBoot(b);
          pasangShell();
          toast('Selamat datang, ' + res.data.me.nama + '!', 'ok');
        });
      }).catch(function (err) {
        btn.disabled = false;
        btn.innerHTML = 'Masuk ke Kelas ' + I('arrow-right', 'ico-sm');
        errEl.textContent = (err && err.message) || 'Gagal masuk. Periksa kembali akun Anda.';
        errEl.style.display = 'block';
      });
    };
  }

  /* ============================================================================
   * SHELL UTAMA (Floating Sidebar + Topbar dengan Combo Box Kelas Aktif)
   * ========================================================================== */
  function pasangShell() {
    var b = Sesi.boot || {};
    var s = b.pengaturan || {};
    var me = Sesi.me || {};
    var menu = b.menu || [];
    var klsAktif = getKelasAktif();
    var infoKls = infoKelasAktif();
    var bisaGantiKelas = !(me.peran === 'GURU_KELAS' && me.id_kelas);

    var navHtml = menu.map(function (m) {
      var badge = (m.id === 'inventaris' && b.badge && b.badge.inventarisRusak > 0)
        ? '<span class="nav-badge">' + b.badge.inventarisRusak + '</span>' : '';
      return '<li><a class="nav-link" data-nav="' + m.id + '" href="#/' + m.id + '">' + I(m.ikon) + '<span>' + esc(m.label) + '</span>' + badge + '</a></li>';
    }).join('');

    var mobHtml = menu.slice(0, 5).map(function (m) {
      return '<a data-nav="' + m.id + '" href="#/' + m.id + '">' + I(m.ikon, 'ico-sm') + '<span>' + esc(m.label.split(' ')[0]) + '</span></a>';
    }).join('');

    var comboKelasHtml = bisaGantiKelas
      ? '<select id="pilih-kelas-aktif" class="kelas-select-pill" title="Pilih Kelas dari Database Kelas">' + opsiComboKelas(klsAktif) + '</select>'
      : '<span class="pill-chip">' + I('school', 'ico-sm') + esc(infoKls.nama_kelas) + '</span>';

    var demoStrip = API.isDemo()
      ? '<div class="demo-strip">' +
          '<span><strong>Mode Demo Lokal</strong> — Data tersimpan di sesi browser ini. Isi <code>GAS_API_URL</code> di <code>js/config.js</code> untuk produksi.</span>' +
          '<button type="button" class="btn btn-sm" id="btn-reset-demo">Reset Data Demo</button>' +
        '</div>'
      : '';

    document.getElementById('app').innerHTML =
      '<div class="shell">' +
        '<aside class="sidebar" aria-label="Menu Utama">' +
          '<div class="brand">' +
            '<div class="brand-logo">' + (s.logo_sekolah ? '<img src="' + esc(s.logo_sekolah) + '" style="width:30px;height:30px;object-fit:contain;border-radius:6px">' : I('graduation-cap', 'ico-lg')) + '</div>' +
            '<div><div class="brand-name">Adm Kelas</div><div class="brand-sub">' + esc(s.nama_sekolah || 'Administrasi Kelas') + '</div></div>' +
          '</div>' +
          '<ul class="nav-list">' + navHtml + '</ul>' +
          '<div class="side-foot">' +
            '<button type="button" class="btn-logout" id="btn-logout">' + I('log-out') + '<span>Keluar</span></button>' +
          '</div>' +
        '</aside>' +
        '<div class="main-col">' +
          demoStrip +
          '<header class="topbar">' +
            '<div class="page-head">' +
              '<h1 id="judul-hal">Dashboard</h1>' +
              '<div class="sub" id="sub-hal">' + esc(infoKls.nama_kelas + ' • Semester ' + (s.semester_aktif || 'Ganjil') + ' ' + (s.tahun_ajaran || '')) + '</div>' +
            '</div>' +
            '<div class="top-tools">' +
              '<div class="search-pill">' + I('search') + '<input id="cari-global" type="text" placeholder="Cari siswa, barang, agenda..."></div>' +
              comboKelasHtml +
              '<span class="pill-chip">' + I('calendar', 'ico-sm') + esc((s.tahun_ajaran || '2026/2027') + ' - ' + (s.semester_aktif || 'Ganjil')) + '</span>' +
              '<button type="button" class="icon-circle" id="btn-segarkan" title="Segarkan data terbaru dari server">' + I('refresh', 'ico-sm') + '</button>' +
              '<div class="avatar-pill" title="' + esc(me.nama + ' (' + labelPeran(me.peran) + ')') + '">' +
                '<span class="avatar-badge">' + esc(inisial(me.nama)) + '</span>' +
                '<span>' + esc(labelPeran(me.peran)) + '</span>' +
              '</div>' +
            '</div>' +
          '</header>' +
          '<main id="isi"></main>' +
        '</div>' +
      '</div>' +
      '<nav class="mob-nav" aria-label="Navigasi Ponsel">' + mobHtml + '</nav>';

    var selKelas = document.getElementById('pilih-kelas-aktif');
    if (selKelas) {
      selKelas.onchange = function () {
        setKelasAktif(selKelas.value);
        var ik = infoKelasAktif();
        var sub = document.getElementById('sub-hal');
        if (sub) sub.textContent = ik.nama_kelas + ' • Semester ' + (s.semester_aktif || 'Ganjil') + ' ' + (s.tahun_ajaran || '');
        toast('Beralih ke ' + ik.nama_kelas, 'info');
        Router.tampilkan();
      };
    }

    document.getElementById('btn-logout').onclick = function () {
      Sesi.hapus();
      setKelasAktif('');
      toast('Anda telah keluar.', 'info');
      tampilkanLogin();
    };
    document.getElementById('btn-segarkan').onclick = function () {
      toast('Menyegarkan data dari server...', 'info');
      Router.muatUlang(true);
    };
    var resetDemoBtn = document.getElementById('btn-reset-demo');
    if (resetDemoBtn) {
      resetDemoBtn.onclick = function () {
        window.DEMO_SERVER.reset();
        Data.hapusSemua();
        toast('Data contoh dikembalikan ke kondisi awal.', 'ok');
        Router.muatUlang(true);
      };
    }

    var cariGlobal = document.getElementById('cari-global');
    cariGlobal.addEventListener('input', C.debounce(function () {
      var q = cariGlobal.value.trim();
      var def = Router.ambilHalaman(Router.aktif);
      if (def && typeof def.onCariGlobal === 'function') def.onCariGlobal(q);
    }, 220));

    Router.onGanti = function (id, def) {
      document.querySelectorAll('[data-nav]').forEach(function (a) {
        a.classList.toggle('aktif', a.getAttribute('data-nav') === id);
      });
      var j = document.getElementById('judul-hal');
      if (j) j.textContent = def.judul || 'Adm Kelas';
      var sub = document.getElementById('sub-hal');
      var ik = infoKelasAktif();
      var cfg = pengaturan();
      if (sub) sub.textContent = ik.nama_kelas + ' • Semester ' + (cfg.semester_aktif || 'Ganjil') + ' ' + (cfg.tahun_ajaran || '');
    };

    Router.tampilkan();

    var daftarPrefetch = menu.slice(0, 5).reduce(function (acc, m) {
      var d = Router.ambilHalaman(m.id);
      if (d && d.muat) return acc.concat(d.muat(Router.state(m.id, d.stateAwal || {})));
      return acc;
    }, []);
    Data.prefetch(daftarPrefetch, false);
  }

  /* ============================================================================
   * 2. DASHBOARD RINGKASAN KELAS
   * ========================================================================== */
  function buatSvgDonut(baik, rr, rb) {
    var tot = Math.max(1, baik + rr + rb);
    var r = 48, cx = 64, cy = 64, circ = 2 * Math.PI * r;
    var segs = [{ v: baik, color: '#0E3B4C' }, { v: rr, color: '#E0B98B' }, { v: rb, color: '#C83E31' }];
    var off = 0;
    var paths = segs.map(function (s) {
      var len = (s.v / tot) * circ;
      var out = '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="none" stroke="' + s.color + '" stroke-width="18" stroke-dasharray="' + len + ' ' + (circ - len) + '" stroke-dashoffset="' + (-off) + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"/>';
      off += len;
      return out;
    }).join('');
    return '<svg width="128" height="128" viewBox="0 0 128 128" aria-label="Grafik inventaris"><circle cx="64" cy="64" r="48" fill="none" stroke="#EFE8DA" stroke-width="18"/>' + paths + '<text x="64" y="61" text-anchor="middle" font-size="18" font-weight="700" fill="#0F2933" class="num-tab">' + (baik + rr + rb) + '</text><text x="64" y="77" text-anchor="middle" font-size="11" fill="#4A6570">Total Unit</text></svg>';
  }

  function buatSvgTren(label, ini, lalu) {
    var w = 440, h = 155, pl = 42, pr = 18, pt = 14, pb = 28;
    var cw = w - pl - pr, ch = h - pt - pb, minY = 75, maxY = 100;
    var px = function (i) { return pl + (i / Math.max(1, label.length - 1)) * cw; };
    var py = function (v) { var val = v == null ? 95 : Math.max(minY, Math.min(maxY, v)); return pt + ((maxY - val) / (maxY - minY)) * ch; };
    var grid = [100, 90, 80].map(function (g) {
      var y = py(g);
      return '<line x1="' + pl + '" y1="' + y + '" x2="' + (w - pr) + '" y2="' + y + '" stroke="#EAE2D3" stroke-dasharray="3 3"/><text x="' + (pl - 8) + '" y="' + (y + 4) + '" text-anchor="end" font-size="10.5" fill="#4A6570">' + g + '%</text>';
    }).join('');
    var ptsIni = label.map(function (_, i) { return px(i) + ',' + py(ini[i] != null ? ini[i] : 96); });
    var ptsLalu = label.map(function (_, i) { return px(i) + ',' + py(lalu[i] != null ? lalu[i] : 93); });
    var areaIni = 'M ' + pl + ',' + (h - pb) + ' L ' + ptsIni.join(' L ') + ' L ' + (w - pr) + ',' + (h - pb) + ' Z';
    var dots = label.map(function (lbl, i) {
      var x = px(i), y1 = py(ini[i] != null ? ini[i] : 96);
      return '<circle cx="' + x + '" cy="' + y1 + '" r="4" fill="#FAF6EE" stroke="#2A7285" stroke-width="2.5"/><text x="' + x + '" y="' + (h - 8) + '" text-anchor="middle" font-size="11" fill="#4A6570">' + esc(lbl) + '</text>';
    }).join('');
    return '<svg viewBox="0 0 ' + w + ' ' + h + '" style="width:100%;height:auto;display:block"><defs><linearGradient id="gTeal" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="#2A7285" stop-opacity="0.22"/><stop offset="100%" stop-color="#2A7285" stop-opacity="0.01"/></linearGradient></defs>' + grid + '<path d="' + areaIni + '" fill="url(#gTeal)"/><polyline fill="none" stroke="#C83E31" stroke-width="2" stroke-dasharray="5 4" points="' + ptsLalu.join(' ') + '"/><polyline fill="none" stroke="#2A7285" stroke-width="2.6" points="' + ptsIni.join(' ') + '"/>' + dots + '</svg>';
  }

  Router.daftar('dashboard', {
    judul: 'Dashboard',
    kerangka: 'dashboard',
    muat: function () { return [['dash.data', { id_kelas: getKelasAktif() }]]; },
    render: function (ctx) {
      var idK = getKelasAktif();
      return Q('dash.data', { id_kelas: idK }).then(function (d) {
        if (ctx.basi() || !d) return;
        var k = d.kpi, rs = d.rekap_semester, inv = d.inventaris_distribusi;
        var deltaSign = k.kehadiran_delta >= 0 ? '↑ +' : '↓ ';
        var pctBaik = inv.total ? Math.round((inv.baik / inv.total) * 100) : 0;
        var pctRR = inv.total ? Math.round((inv.rusak_ringan / inv.total) * 100) : 0;
        var pctRB = inv.total ? Math.round((inv.rusak_berat / inv.total) * 100) : 0;

        var agendaHtml = (d.agenda_terdekat || []).length
          ? d.agenda_terdekat.map(function (a, idx) {
              var badgeCls = a.kategori === 'Jadwal Ujian' ? 'b-ujian' : (a.kategori.indexOf('Libur') > -1 ? 'b-alfa' : 'b-izin');
              var ketHari = a.selisih_hari > 0 ? (' — ' + a.selisih_hari + ' hari lagi') : (a.selisih_hari === 0 ? ' — Hari ini' : ' — ' + formatTglIndo(a.tanggal_mulai));
              return '<div class="agenda-item"><div style="display:flex;align-items:center;gap:10px;min-width:0"><span class="agenda-num">' + (idx + 1) + '</span><div style="min-width:0"><div style="font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">' + esc(a.nama_agenda) + '</div><div class="muted" style="font-size:12px">' + esc(formatTglIndo(a.tanggal_mulai) + ketHari) + '</div></div></div><span class="badge ' + badgeCls + '">' + esc(a.kategori.replace('Jadwal ', '')) + '</span></div>';
            }).join('')
          : '<div class="muted" style="padding:12px 0">Belum ada agenda kalender terdaftar.</div>';

        ctx.el.innerHTML =
          '<div class="kpi-grid">' +
            '<div class="kpi-card"><div class="kpi-top"><span class="kpi-label">Total Siswa Aktif</span><span class="kpi-ico">' + I('users') + '</span></div><div class="kpi-val num-tab">' + k.total_siswa + ' Siswa</div><span class="badge b-hadir">' + k.laki_laki + ' L • ' + k.perempuan + ' P</span></div>' +
            '<div class="kpi-card"><div class="kpi-top"><span class="kpi-label">Kehadiran ' + esc(d.nama_bulan_aktif) + '</span><span class="kpi-ico">' + I('calendar-check') + '</span></div><div class="kpi-val num-tab">' + k.kehadiran_bulan_pct + '%</div><span class="badge ' + (k.kehadiran_delta >= 0 ? 'b-hadir' : 'b-sakit') + '">' + deltaSign + k.kehadiran_delta + '% vs bln lalu</span></div>' +
            '<div class="kpi-card kpi-crimson"><div class="kpi-top"><span class="kpi-label">Perlu Perhatian (I/S/A)</span><span class="kpi-ico">' + I('alert-triangle') + '</span></div><div class="kpi-val num-tab">' + k.perhatian_jumlah + ' Siswa</div><span class="badge b-alfa">' + k.perhatian_rincian.S + ' Sakit • ' + k.perhatian_rincian.I + ' Izin • ' + k.perhatian_rincian.A + ' Alfa</span></div>' +
            '<div class="kpi-card"><div class="kpi-top"><span class="kpi-label">Kondisi Inventaris Baik</span><span class="kpi-ico">' + I('archive') + '</span></div><div class="kpi-val num-tab">' + k.inventaris_baik_pct + '%</div><span class="badge b-hadir">' + k.inventaris_baik + '/' + k.inventaris_total + ' Unit Baik</span></div>' +
          '</div>' +

          '<div class="grid-dash-mid">' +
            '<section class="card"><div class="card-head"><div><h2 class="card-title">Rekap Kehadiran Semester</h2><p class="card-sub">Akumulasi presensi siswa periode ' + esc(d.semester + ' ' + d.tahun_ajaran) + '</p></div><a href="#/presensi" class="btn btn-ghost btn-sm">Lihat Detail →</a></div>' +
              '<div class="stacked-bar"><div class="stacked-seg" style="width:' + rs.pct.H + '%;background:#0E3B4C"></div><div class="stacked-seg" style="width:' + rs.pct.I + '%;background:#2A7285"></div><div class="stacked-seg" style="width:' + rs.pct.S + '%;background:#E0B98B"></div><div class="stacked-seg" style="width:' + rs.pct.A + '%;background:#C83E31"></div></div>' +
              '<div class="mini-stat-grid">' +
                '<div class="mini-stat"><div class="lbl"><span class="dot" style="color:#0E3B4C"></span> Hadir</div><div class="val num-tab">' + rs.pct.H + '%</div></div>' +
                '<div class="mini-stat"><div class="lbl"><span class="dot" style="color:#2A7285"></span> Izin</div><div class="val num-tab">' + rs.pct.I + '%</div></div>' +
                '<div class="mini-stat"><div class="lbl"><span class="dot" style="color:#E0B98B"></span> Sakit</div><div class="val num-tab">' + rs.pct.S + '%</div></div>' +
                '<div class="mini-stat"><div class="lbl"><span class="dot" style="color:#C83E31"></span> Alfa</div><div class="val num-tab">' + rs.pct.A + '%</div></div>' +
              '</div></section>' +

            '<section class="card"><div class="card-head"><div><h2 class="card-title">Distribusi Kondisi Inventaris</h2><p class="card-sub">Ringkasan kelayakan sarpras ' + esc(infoKelasAktif().nama_kelas) + '</p></div><a href="#/inventaris" class="btn btn-ghost btn-sm">Lihat KIR →</a></div>' +
              '<div class="donut-wrap">' + buatSvgDonut(inv.baik, inv.rusak_ringan, inv.rusak_berat) +
                '<div class="donut-legend">' +
                  '<div class="leg-row"><span class="leg-lbl"><span class="dot" style="color:#0E3B4C"></span> Baik</span><strong class="num-tab">' + inv.baik + ' (' + pctBaik + '%)</strong></div>' +
                  '<div class="leg-row"><span class="leg-lbl"><span class="dot" style="color:#E0B98B"></span> Rusak Ringan</span><strong class="num-tab">' + inv.rusak_ringan + ' (' + pctRR + '%)</strong></div>' +
                  '<div class="leg-row"><span class="leg-lbl"><span class="dot" style="color:#C83E31"></span> Rusak Berat</span><strong class="num-tab">' + inv.rusak_berat + ' (' + pctRB + '%)</strong></div>' +
                '</div></div></section>' +
          '</div>' +

          '<div class="grid-dash-bot">' +
            '<section class="card"><div class="card-head"><div><h2 class="card-title">Tren Kehadiran Mingguan</h2><p class="card-sub">Perbandingan persentase kehadiran per minggu</p></div><div class="toolbar-grp" style="font-size:12px"><span style="color:#2A7285;font-weight:600">● Bulan Ini</span><span style="color:#C83E31;font-weight:600">● Bulan Lalu</span></div></div>' + buatSvgTren(d.tren_mingguan.label, d.tren_mingguan.bulan_ini, d.tren_mingguan.bulan_lalu) + '</section>' +
            '<section class="card"><div class="card-head"><div><h2 class="card-title">Agenda Terdekat & Aksi Cepat</h2><p class="card-sub">Jadwal penting dari Kalender Pendidikan</p></div><a href="#/kalender" class="btn btn-ghost btn-sm">Semua Agenda →</a></div><div class="agenda-list">' + agendaHtml + '</div><div class="toolbar-grp"><a href="#/presensi" class="btn btn-primary">' + I('plus', 'ico-sm') + ' Input Presensi Hari Ini</a><button type="button" class="btn" id="dash-cetak">' + I('printer', 'ico-sm') + ' Cetak Rekap</button></div></section>' +
          '</div>';

        ctx.on('click', '#dash-cetak', function () {
          var cfg = pengaturan();
          Q('presensi.rekap', { mode: 'semester', id_kelas: idK, tahun_ajaran: cfg.tahun_ajaran, semester: cfg.semester_aktif }).then(cetakRekapPresensi);
        });
      });
    }
  });

  /* ============================================================================
   * 3. DAFTAR HADIR SISWA (PRESENSI & REKAP)
   * ========================================================================== */
  function cetakRekapPresensi(rekap) {
    var kls = infoKelasAktif();
    var judul = rekap.mode === 'bulanan' ? 'REKAPITULASI PRESENSI BULANAN' : 'REKAPITULASI PRESENSI SEMESTER';
    var sub = kls.nama_kelas + ' • ' + (rekap.mode === 'bulanan' ? ('Bulan ' + rekap.nama_bulan + ' ' + rekap.tahun + ' • ') : '') + 'Tahun Ajaran ' + rekap.tahun_ajaran + ' (' + rekap.semester + ')';
    var rowsHtml = (rekap.baris || []).map(function (b, i) {
      return '<tr><td style="text-align:center">' + (i + 1) + '</td><td>' + esc(b.nis) + '</td><td>' + esc(b.nama_lengkap) + '</td><td style="text-align:center">' + b.H + '</td><td style="text-align:center">' + b.I + '</td><td style="text-align:center">' + b.S + '</td><td style="text-align:center">' + b.A + '</td><td style="text-align:center">' + b.persen_hadir + '%</td></tr>';
    }).join('');
    bukaPratinjauCetak(judul, sub, '<table class="tbl-print"><thead><tr><th>No</th><th>NIS</th><th>Nama Siswa</th><th>Hadir</th><th>Izin</th><th>Sakit</th><th>Alfa</th><th>% Hadir</th></tr></thead><tbody>' + rowsHtml + '</tbody></table>');
  }

  Router.daftar('presensi', {
    judul: 'Daftar Hadir Siswa',
    kerangka: 'tabel',
    stateAwal: { tab: 'harian', tanggal: '', bulan: new Date().getMonth() + 1, semester: '', cari: '' },
    muat: function (st) {
      var cfg = pengaturan(), idK = getKelasAktif();
      var sem = st.semester || cfg.semester_aktif || 'Ganjil';
      if (st.tab === 'bulanan') return [['presensi.rekap', { mode: 'bulanan', id_kelas: idK, bulan: st.bulan, semester: sem }]];
      if (st.tab === 'semester') return [['presensi.rekap', { mode: 'semester', id_kelas: idK, semester: sem }]];
      return [['presensi.hari', { id_kelas: idK, tanggal: st.tanggal || hariIni(), semester: sem }]];
    },
    onCariGlobal: function (q) { Router.state('presensi').cari = q; Router.tampilkan({ diam: true }); },
    render: function (ctx) {
      var st = ctx.st, cfg = pengaturan(), idK = getKelasAktif();
      if (!st.tanggal) st.tanggal = hariIni();
      if (!st.semester) st.semester = cfg.semester_aktif || 'Ganjil';

      var req = st.tab === 'harian'
        ? Q('presensi.hari', { id_kelas: idK, tanggal: st.tanggal, semester: st.semester })
        : Q('presensi.rekap', { mode: st.tab === 'bulanan' ? 'bulanan' : 'semester', id_kelas: idK, bulan: st.bulan, semester: st.semester });

      return req.then(function (data) {
        if (ctx.basi() || !data) return;
        var qCari = (st.cari || '').toLowerCase();
        var tabsHtml =
          '<div class="tabs">' +
            '<button type="button" class="tab-btn ' + (st.tab === 'harian' ? 'aktif' : '') + '" data-tab="harian">Input Harian</button>' +
            '<button type="button" class="tab-btn ' + (st.tab === 'bulanan' ? 'aktif' : '') + '" data-tab="bulanan">Rekap Bulanan 1–31</button>' +
            '<button type="button" class="tab-btn ' + (st.tab === 'semester' ? 'aktif' : '') + '" data-tab="semester">Rekap Semester</button>' +
          '</div>';

        if (st.tab === 'harian') {
          var draft = {};
          data.daftar.forEach(function (r) {
            draft[r.id_siswa] = { status: r.status || '', keterangan: r.keterangan || '', url_lampiran: r.url_lampiran || '', lampiran_data_url: '' };
          });
          var hitungRingkas = function () {
            var c = { H: 0, I: 0, S: 0, A: 0 };
            Object.keys(draft).forEach(function (k) { if (c[draft[k].status] !== undefined) c[draft[k].status]++; });
            return c;
          };
          var c0 = hitungRingkas();
          var alertKal = (data.info_kalender || []).length
            ? '<div class="alert alert-warn">' + I('info', 'ico-sm') + '<div><strong>Info Kalender Pendidikan:</strong> Tanggal ' + formatTglIndo(data.tanggal) + ' bertepatan dengan <strong>' + esc(data.info_kalender.map(function (x) { return x.nama_agenda + ' (' + x.kategori + ')'; }).join(', ')) + '</strong>.</div></div>' : '';
          var alertLock = data.terkunci
            ? '<div class="alert alert-info">' + I('lock', 'ico-sm') + '<div>Tanggal lampau hanya dapat dilihat oleh Guru Mapel. Koreksi dilakukan oleh Guru Kelas / Admin Operator.</div></div>' : '';

          var listFilter = data.daftar.filter(function (s) {
            return !qCari || s.nama_lengkap.toLowerCase().indexOf(qCari) > -1 || String(s.nis).indexOf(qCari) > -1;
          });

          var rowsHtml = listFilter.length ? listFilter.map(function (s) {
            var d = draft[s.id_siswa], dis = data.terkunci ? 'disabled' : '';
            var pills = ['H', 'I', 'S', 'A'].map(function (kode) {
              return '<button type="button" class="pres-pill ' + (d.status === kode ? 'on-' + kode : '') + '" data-sid="' + esc(s.id_siswa) + '" data-st="' + kode + '" ' + dis + '>' + kode + '</button>';
            }).join('');
            return '<tr><td class="num-tab muted">' + esc(s.nis) + '</td><td><strong>' + esc(s.nama_lengkap) + '</strong></td><td><span class="badge ' + (s.jenis_kelamin === 'L' ? 'b-izin' : 'b-ujian') + '">' + esc(s.jenis_kelamin) + '</span></td><td><div class="pres-pills">' + pills + '</div></td><td><input type="text" class="inp-ket" data-sid="' + esc(s.id_siswa) + '" value="' + esc(d.keterangan) + '" placeholder="Catatan singkat..." ' + dis + '></td><td style="text-align:center"><label class="btn btn-icon ' + (d.url_lampiran ? 'btn-jade' : '') + '">' + I(d.url_lampiran ? 'camera' : 'paperclip', 'ico-sm') + '<input type="file" accept="image/*" class="sr-only inp-lampiran" data-sid="' + esc(s.id_siswa) + '" ' + dis + '></label></td></tr>';
          }).join('') : '<tr><td colspan="6"><div class="empty-state"><p>Belum ada siswa aktif di ' + esc(infoKelasAktif().nama_kelas) + '.</p></div></td></tr>';

          ctx.el.innerHTML =
            '<div class="toolbar-grp"><span class="badge b-hadir"><span class="dot"></span> Hadir: <b id="cnt-H">' + c0.H + '</b></span><span class="badge b-izin"><span class="dot"></span> Izin: <b id="cnt-I">' + c0.I + '</b></span><span class="badge b-sakit"><span class="dot"></span> Sakit: <b id="cnt-S">' + c0.S + '</b></span><span class="badge b-alfa"><span class="dot"></span> Alfa: <b id="cnt-A">' + c0.A + '</b></span></div>' +
            '<section class="card">' + tabsHtml +
              '<div class="toolbar"><div class="toolbar-grp"><input type="date" id="pres-tgl" value="' + esc(st.tanggal) + '"><select id="pres-sem"><option value="Ganjil" ' + (st.semester === 'Ganjil' ? 'selected' : '') + '>Semester Ganjil</option><option value="Genap" ' + (st.semester === 'Genap' ? 'selected' : '') + '>Semester Genap</option></select></div>' +
              '<div class="toolbar-grp">' + (!data.terkunci ? '<button type="button" class="btn btn-jade" id="btn-hadir-semua">' + I('check', 'ico-sm') + ' Tandai Hadir Semua</button><button type="button" class="btn btn-primary" id="btn-simpan-pres">' + I('save', 'ico-sm') + ' Simpan Presensi</button>' : '') + '</div></div>' +
              alertKal + alertLock +
              '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>NIS</th><th>Nama Siswa</th><th>L/P</th><th>Status Kehadiran</th><th>Keterangan</th><th style="text-align:center">Lampiran</th></tr></thead><tbody>' + rowsHtml + '</tbody></table></div></section>';

          var segarkanCounter = function () {
            var c = hitungRingkas();
            ['H', 'I', 'S', 'A'].forEach(function (k) { var e = ctx.el.querySelector('#cnt-' + k); if (e) e.textContent = c[k]; });
          };
          ctx.on('click', '.pres-pill', function (_, btn) {
            var sid = btn.getAttribute('data-sid'), kode = btn.getAttribute('data-st');
            draft[sid].status = kode;
            btn.parentNode.querySelectorAll('.pres-pill').forEach(function (p) { p.className = 'pres-pill' + (p.getAttribute('data-st') === kode ? ' on-' + kode : ''); });
            segarkanCounter();
          });
          ctx.on('input', '.inp-ket', function (_, inp) { draft[inp.getAttribute('data-sid')].keterangan = inp.value; });
          ctx.on('change', '.inp-lampiran', function (_, inp) {
            var f = inp.files && inp.files[0]; if (!f) return;
            C.kompresGambar(f, 800, 0.75).then(function (u) { draft[inp.getAttribute('data-sid')].lampiran_data_url = u; inp.parentNode.classList.add('btn-jade'); toast('Lampiran siap disimpan.', 'ok'); }).catch(function (er) { toast(er.message, 'err'); });
          });
          ctx.on('click', '#btn-hadir-semua', function () {
            Object.keys(draft).forEach(function (sid) { draft[sid].status = 'H'; });
            ctx.el.querySelectorAll('.pres-pills').forEach(function (grp) { grp.querySelectorAll('.pres-pill').forEach(function (p) { p.className = 'pres-pill' + (p.getAttribute('data-st') === 'H' ? ' on-H' : ''); }); });
            segarkanCounter();
            toast('Semua siswa ditandai Hadir (H). Klik Simpan Presensi.', 'info');
          });
          ctx.on('click', '#btn-simpan-pres', function (_, btn) {
            var items = Object.keys(draft).filter(function (sid) { return !!draft[sid].status; }).map(function (sid) { return Object.assign({ id_siswa: sid }, draft[sid]); });
            if (!items.length) { toast('Pilih status kehadiran minimal 1 siswa.', 'warn'); return; }
            btn.disabled = true; btn.textContent = 'Menyimpan...';
            T('presensi.simpan', { id_kelas: idK, tanggal: st.tanggal, semester: st.semester, items: items }, {
              sesudah: [['presensi.hari', { id_kelas: idK, tanggal: st.tanggal, semester: st.semester }], ['dash.data', { id_kelas: idK }]]
            }).then(function (res) { toast(res.message, 'ok'); Router.tampilkan({ diam: true }); })
              .catch(function (er) { btn.disabled = false; btn.innerHTML = I('save', 'ico-sm') + ' Simpan Presensi'; toast(er.message, 'err'); });
          });
        } else if (st.tab === 'bulanan') {
          var blnOpsi = (st.semester === 'Genap' ? [1, 2, 3, 4, 5, 6] : [7, 8, 9, 10, 11, 12]).map(function (m) {
            return '<option value="' + m + '" ' + (Number(st.bulan) === m ? 'selected' : '') + '>' + NAMA_BULAN[m] + ' ' + data.tahun + '</option>';
          }).join('');
          var thDays = ''; for (var d = 1; d <= data.jumlah_hari_bulan; d++) thDays += '<th>' + d + '</th>';
          var bodyM = data.baris.filter(function (b) { return !qCari || b.nama_lengkap.toLowerCase().indexOf(qCari) > -1 || String(b.nis).indexOf(qCari) > -1; }).map(function (b) {
            var cells = '';
            for (var dd = 1; dd <= data.jumlah_hari_bulan; dd++) {
              var v = b.hari && b.hari[dd];
              cells += '<td>' + (v ? '<span class="m-cell m-' + v + '">' + v + '</span>' : '<span class="muted">·</span>') + '</td>';
            }
            return '<tr><td><strong>' + esc(b.nama_lengkap) + '</strong><div class="muted" style="font-size:11px">' + esc(b.nis) + '</div></td>' + cells + '<td class="num-tab"><b>' + b.H + '</b></td><td class="num-tab">' + b.I + '</td><td class="num-tab">' + b.S + '</td><td class="num-tab">' + b.A + '</td><td class="num-tab"><b>' + b.persen_hadir + '%</b></td></tr>';
          }).join('');

          ctx.el.innerHTML = '<section class="card">' + tabsHtml +
            '<div class="toolbar"><div class="toolbar-grp"><select id="pres-sem"><option value="Ganjil" ' + (st.semester === 'Ganjil' ? 'selected' : '') + '>Semester Ganjil</option><option value="Genap" ' + (st.semester === 'Genap' ? 'selected' : '') + '>Semester Genap</option></select><select id="pres-bln">' + blnOpsi + '</select><span class="badge b-izin">' + data.hari_tercatat + ' Hari • Rata-rata ' + data.ringkasan.persen_hadir + '%</span></div><div class="toolbar-grp"><button type="button" class="btn" id="btn-cetak-rekap">' + I('printer', 'ico-sm') + ' Cetak PDF</button><button type="button" class="btn" id="btn-xls-rekap">' + I('download', 'ico-sm') + ' Ekspor Excel</button></div></div>' +
            '<div class="tbl-wrap"><table class="tbl tbl-matriks"><thead><tr><th>Siswa</th>' + thDays + '<th>H</th><th>I</th><th>S</th><th>A</th><th>%</th></tr></thead><tbody>' + bodyM + '</tbody></table></div></section>';
        } else {
          var bodyS = data.baris.filter(function (b) { return !qCari || b.nama_lengkap.toLowerCase().indexOf(qCari) > -1 || String(b.nis).indexOf(qCari) > -1; }).map(function (b, idx) {
            return '<tr><td class="num-tab">' + (idx + 1) + '</td><td class="num-tab">' + esc(b.nis) + '</td><td><strong>' + esc(b.nama_lengkap) + '</strong></td><td class="num-tab">' + b.H + '</td><td class="num-tab">' + b.I + '</td><td class="num-tab">' + b.S + '</td><td class="num-tab">' + b.A + '</td><td class="num-tab"><strong>' + b.persen_hadir + '%</strong></td><td>' + (b.peringatan ? '<span class="badge b-alfa">Perlu Perhatian (&lt;85%)</span>' : '<span class="badge b-hadir">Baik</span>') + '</td></tr>';
          }).join('');
          ctx.el.innerHTML = '<section class="card">' + tabsHtml +
            '<div class="toolbar"><div class="toolbar-grp"><select id="pres-sem"><option value="Ganjil" ' + (st.semester === 'Ganjil' ? 'selected' : '') + '>Semester Ganjil</option><option value="Genap" ' + (st.semester === 'Genap' ? 'selected' : '') + '>Semester Genap</option></select><span class="badge b-hadir">Rata-rata Semester: ' + data.ringkasan.persen_hadir + '%</span></div><div class="toolbar-grp"><button type="button" class="btn" id="btn-cetak-rekap">' + I('printer', 'ico-sm') + ' Cetak PDF</button><button type="button" class="btn" id="btn-xls-rekap">' + I('download', 'ico-sm') + ' Ekspor Excel</button></div></div>' +
            '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>No</th><th>NIS</th><th>Nama Siswa</th><th>Hadir</th><th>Izin</th><th>Sakit</th><th>Alfa</th><th>% Hadir</th><th>Status</th></tr></thead><tbody>' + bodyS + '</tbody></table></div></section>';
        }

        ctx.on('click', '.tab-btn', function (_, b) {
          st.tab = b.getAttribute('data-tab');
          if (st.tab === 'bulanan') {
            var vb = st.semester === 'Genap' ? [1, 2, 3, 4, 5, 6] : [7, 8, 9, 10, 11, 12];
            if (vb.indexOf(Number(st.bulan)) === -1) st.bulan = vb[0];
          }
          Router.tampilkan();
        });
        ctx.on('change', '#pres-tgl', function (_, inp) { st.tanggal = inp.value; Router.tampilkan(); });
        ctx.on('change', '#pres-sem', function (_, sel) { st.semester = sel.value; st.bulan = st.semester === 'Genap' ? 1 : 7; Router.tampilkan(); });
        ctx.on('change', '#pres-bln', function (_, sel) { st.bulan = Number(sel.value); Router.tampilkan(); });
        ctx.on('click', '#btn-cetak-rekap', function () { cetakRekapPresensi(data); });
        ctx.on('click', '#btn-xls-rekap', function () {
          XLS.eksporExcel('Rekap-Presensi-' + infoKelasAktif().nama_kelas + '-' + data.mode + '.xls',
            ['NIS', 'NISN', 'Nama Siswa', 'L/P', 'Hadir', 'Izin', 'Sakit', 'Alfa', '% Hadir'],
            data.baris.map(function (b) { return [b.nis, b.nisn, b.nama_lengkap, b.jenis_kelamin, b.H, b.I, b.S, b.A, b.persen_hadir + '%']; })
          );
          toast('Berkas Excel (.xls) berhasil diunduh.', 'ok');
        });
      });
    }
  });

  /* ============================================================================
   * 4. BUKU INDUK / BIODATA SISWA (COMBO BOX KELAS + IMPOR/EKSPOR EXCEL .XLSX/.XLS/.CSV)
   * ========================================================================== */
  function bukaDrawerSiswa(siswa, readOnly) {
    var s = siswa || {};
    var fotoDataUrl = '';
    var dis = readOnly ? 'disabled' : '';
    var idKDefault = s.id_kelas || getKelasAktif();
    var thumb = s.url_foto
      ? '<img src="' + esc(s.url_foto) + '" class="foto-thumb" style="width:64px;height:64px" id="prev-foto-siswa">'
      : '<div class="foto-thumb" style="width:64px;height:64px;font-size:18px" id="prev-foto-siswa">' + esc(inisial(s.nama_lengkap || 'SW')) + '</div>';

    var body =
      '<form id="form-siswa" style="display:grid;gap:14px">' +
        '<div class="form-section">' +
          '<h3>' + I('user', 'ico-sm') + ' 1. Identitas Siswa</h3>' +
          '<div class="field"><label>Kelas (Database Kelas) *</label><select name="id_kelas" ' + dis + '>' + opsiComboKelas(idKDefault) + '</select></div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>NIS *</label><input name="nis" value="' + esc(s.nis || '') + '" required ' + dis + '></div>' +
            '<div class="field"><label>NISN (10 digit)</label><input name="nisn" value="' + esc(s.nisn || '') + '" maxlength="10" ' + dis + '></div>' +
          '</div>' +
          '<div class="field"><label>Nama Lengkap *</label><input name="nama_lengkap" value="' + esc(s.nama_lengkap || '') + '" required ' + dis + '></div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Jenis Kelamin</label><select name="jenis_kelamin" ' + dis + '><option value="L" ' + (s.jenis_kelamin !== 'P' ? 'selected' : '') + '>Laki-laki (L)</option><option value="P" ' + (s.jenis_kelamin === 'P' ? 'selected' : '') + '>Perempuan (P)</option></select></div>' +
            '<div class="field"><label>Status Siswa</label><select name="status_siswa" ' + dis + '>' + ['Aktif', 'Pindah', 'Lulus', 'Keluar'].map(function (st) { return '<option ' + ((s.status_siswa || 'Aktif') === st ? 'selected' : '') + '>' + st + '</option>'; }).join('') + '</select></div>' +
          '</div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Tempat Lahir</label><input name="tempat_lahir" value="' + esc(s.tempat_lahir || '') + '" ' + dis + '></div>' +
            '<div class="field"><label>Tanggal Lahir</label><input type="date" name="tanggal_lahir" value="' + esc(s.tanggal_lahir || '') + '" ' + dis + '></div>' +
          '</div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Agama</label><input name="agama" value="' + esc(s.agama || 'Islam') + '" ' + dis + '></div>' +
            '<div class="field"><label>Alamat Siswa</label><input name="alamat_siswa" value="' + esc(s.alamat_siswa || '') + '" ' + dis + '></div>' +
          '</div>' +
        '</div>' +

        '<div class="form-section">' +
          '<h3>' + I('users', 'ico-sm') + ' 2. Data Orang Tua & Wali</h3>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Nama Ayah</label><input name="nama_ayah" value="' + esc(s.nama_ayah || '') + '" ' + dis + '></div>' +
            '<div class="field"><label>Pekerjaan Ayah</label><input name="pekerjaan_ayah" value="' + esc(s.pekerjaan_ayah || '') + '" ' + dis + '></div>' +
          '</div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Nama Ibu</label><input name="nama_ibu" value="' + esc(s.nama_ibu || '') + '" ' + dis + '></div>' +
            '<div class="field"><label>Pekerjaan Ibu</label><input name="pekerjaan_ibu" value="' + esc(s.pekerjaan_ibu || '') + '" ' + dis + '></div>' +
          '</div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Nama Wali (opsional)</label><input name="nama_wali" value="' + esc(s.nama_wali || '') + '" ' + dis + '></div>' +
            '<div class="field"><label>Pekerjaan Wali</label><input name="pekerjaan_wali" value="' + esc(s.pekerjaan_wali || '') + '" ' + dis + '></div>' +
          '</div>' +
          '<div class="field"><label>Alamat Orang Tua / Wali</label><input name="alamat_ortu_wali" value="' + esc(s.alamat_ortu_wali || '') + '" ' + dis + '></div>' +
          '<div class="field"><label>Nomor WhatsApp / HP Wali</label><input name="no_hp_wali" value="' + esc(s.no_hp_wali || '') + '" placeholder="0812xxxxxxxx" ' + dis + '></div>' +
        '</div>' +

        '<div class="form-section">' +
          '<h3>' + I('camera', 'ico-sm') + ' 3. Pasfoto Siswa <span class="badge b-hadir" style="margin-left:auto">&lt; 250 KB</span></h3>' +
          '<label class="dropzone">' + thumb +
            '<div><strong>' + (readOnly ? 'Pasfoto Siswa' : 'Unggah Pasfoto Baru') + '</strong><div class="muted" style="font-size:12px">JPG/PNG, otomatis dikompresi di browser</div></div>' +
            (!readOnly ? '<input type="file" accept="image/*" id="inp-foto-siswa" class="sr-only">' : '') +
          '</label>' +
        '</div>' +
      '</form>';

    var foot = readOnly
      ? '<button type="button" class="btn" id="btn-cetak-satu">' + I('printer', 'ico-sm') + ' Cetak Biodata</button><button type="button" class="btn btn-primary" id="btn-tutup-d">Tutup</button>'
      : '<div>' + (s.id_siswa ? '<button type="button" class="btn btn-danger-outline btn-sm" id="btn-hapus-siswa">' + I('trash', 'ico-sm') + ' Hapus Siswa</button>' : '') + '</div>' +
        '<div class="toolbar-grp"><button type="button" class="btn" id="btn-batal-siswa">Batal</button><button type="button" class="btn btn-primary" id="btn-simpan-siswa">' + I('save', 'ico-sm') + ' Simpan Biodata</button></div>';

    bukaModal({
      judul: readOnly ? 'Detail Biodata Siswa' : (s.id_siswa ? 'Edit Biodata Siswa' : 'Tambah Siswa Baru'),
      sub: 'Lengkapi 3 bagian data buku induk siswa',
      drawer: true,
      body: body,
      foot: foot,
      onMount: function (root, tutup) {
        var inpFoto = root.querySelector('#inp-foto-siswa');
        if (inpFoto) {
          inpFoto.onchange = function () {
            var f = inpFoto.files && inpFoto.files[0]; if (!f) return;
            C.kompresGambar(f, 600, 0.75).then(function (dUrl) {
              fotoDataUrl = dUrl;
              var prev = root.querySelector('#prev-foto-siswa');
              if (prev) { var img = document.createElement('img'); img.src = dUrl; img.className = 'foto-thumb'; img.style.width = '64px'; img.style.height = '64px'; prev.replaceWith(img); }
              toast('Pasfoto siap disimpan.', 'ok');
            }).catch(function (er) { toast(er.message, 'err'); });
          };
        }
        var btnTutup = root.querySelector('#btn-tutup-d') || root.querySelector('#btn-batal-siswa');
        if (btnTutup) btnTutup.onclick = tutup;
        var btnCetakSatu = root.querySelector('#btn-cetak-satu');
        if (btnCetakSatu) btnCetakSatu.onclick = function () { tutup(); cetakSatuSiswa(s); };
        var btnHapus = root.querySelector('#btn-hapus-siswa');
        if (btnHapus) {
          btnHapus.onclick = function () {
            if (!confirm('Hapus data siswa "' + s.nama_lengkap + '"?')) return;
            var idK = getKelasAktif();
            T('siswa.delete', { id_siswa: s.id_siswa }, { sesudah: [['siswa.list', { id_kelas: idK }], ['dash.data', { id_kelas: idK }]] })
              .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); })
              .catch(function (er) { toast(er.message, 'err'); });
          };
        }
        var btnSimpan = root.querySelector('#btn-simpan-siswa');
        if (btnSimpan) {
          btnSimpan.onclick = function () {
            var fd = new FormData(root.querySelector('#form-siswa'));
            var payload = { id_siswa: s.id_siswa || '', url_foto: s.url_foto || '', foto_data_url: fotoDataUrl };
            fd.forEach(function (v, k) { payload[k] = v; });
            var idK = getKelasAktif();
            btnSimpan.disabled = true; btnSimpan.textContent = 'Menyimpan...';
            T('siswa.save', payload, { sesudah: [['siswa.list', { id_kelas: idK }], ['dash.data', { id_kelas: idK }]] })
              .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); })
              .catch(function (er) { btnSimpan.disabled = false; btnSimpan.innerHTML = I('save', 'ico-sm') + ' Simpan Biodata'; toast(er.message, 'err'); });
          };
        }
      }
    });
  }

  function cetakSatuSiswa(s) {
    var kls = infoKelasAktif(), cfg = pengaturan();
    var rows = [
      ['Kelas', kls.nama_kelas],
      ['NIS / NISN', (s.nis || '-') + ' / ' + (s.nisn || '-')],
      ['Nama Lengkap', s.nama_lengkap || '-'],
      ['Jenis Kelamin', s.jenis_kelamin === 'P' ? 'Perempuan' : 'Laki-laki'],
      ['Tempat, Tanggal Lahir', (s.tempat_lahir || '-') + ', ' + formatTglIndo(s.tanggal_lahir)],
      ['Agama', s.agama || '-'],
      ['Alamat Siswa', s.alamat_siswa || '-'],
      ['Nama & Pekerjaan Ayah', (s.nama_ayah || '-') + ' (' + (s.pekerjaan_ayah || '-') + ')'],
      ['Nama & Pekerjaan Ibu', (s.nama_ibu || '-') + ' (' + (s.pekerjaan_ibu || '-') + ')'],
      ['Wali (jika ada)', s.nama_wali ? (s.nama_wali + ' (' + (s.pekerjaan_wali || '-') + ')') : '-'],
      ['Alamat Orang Tua / Wali', s.alamat_ortu_wali || '-'],
      ['No. Telepon / WA Wali', s.no_hp_wali || '-'],
      ['Status Siswa', s.status_siswa || 'Aktif']
    ].map(function (r) { return '<tr><th style="width:36%;text-align:left">' + esc(r[0]) + '</th><td>' + esc(r[1]) + '</td></tr>'; }).join('');
    bukaPratinjauCetak('LEMBAR BIODATA BUKU INDUK SISWA', kls.nama_kelas + ' • Tahun Ajaran ' + (cfg.tahun_ajaran || ''), '<table class="tbl-print"><tbody>' + rows + '</tbody></table>');
  }

  function bukaModalImporExcel() {
    var parsedRows = [];
    var idKDefault = getKelasAktif();

    bukaModal({
      judul: 'Impor Data Siswa dari Excel (.xlsx / .xls / .csv)',
      sub: 'Unggah file Excel langsung dari laptop, tempel dari Excel, atau unduh template resmi',
      lebar: true,
      body:
        '<div class="toolbar" style="margin-bottom:0">' +
          '<div class="field" style="flex:1;min-width:190px"><label>Kelas Tujuan (Default jika kolom Kelas kosong)</label><select id="xls-kelas">' + opsiComboKelas(idKDefault) + '</select></div>' +
          '<button type="button" class="btn" id="btn-unduh-tpl" style="align-self:flex-end">' + I('download', 'ico-sm') + ' Unduh Template Excel</button>' +
        '</div>' +
        '<label class="dropzone" style="flex-direction:column;gap:6px">' +
          I('upload', 'ico-lg') +
          '<div><strong>Klik untuk pilih file Excel dari Laptop (.xlsx, .xls, .csv)</strong></div>' +
          '<div class="muted" style="font-size:12px">Header otomatis dikenali: NIS, NISN, Nama Lengkap, L/P, Kelas, Nama Ayah, Pekerjaan Ayah, Alamat, No HP Wali</div>' +
          '<input type="file" id="inp-file-xls" accept=".xlsx,.xls,.csv,.txt" class="sr-only">' +
        '</label>' +
        '<div class="field"><label>Atau Tempel (Copy–Paste) Langsung dari Tabel Excel:</label><textarea id="ta-xls" rows="4" placeholder="Blok baris di Microsoft Excel → Ctrl+C → Tempel (Ctrl+V) di kotak ini..."></textarea></div>' +
        '<div id="xls-preview"></div>',
      foot: '<span class="muted" id="xls-count" style="font-size:13px">Belum ada baris dimuat</span><div class="toolbar-grp"><button type="button" class="btn" id="xls-batal">Batal</button><button type="button" class="btn btn-primary" id="xls-proses" disabled>' + I('upload', 'ico-sm') + ' Impor ke Buku Induk</button></div>',
      onMount: function (root, tutup) {
        var renderPrev = function (rows) {
          parsedRows = rows || [];
          var btn = root.querySelector('#xls-proses');
          var cnt = root.querySelector('#xls-count');
          var prev = root.querySelector('#xls-preview');
          btn.disabled = !parsedRows.length;
          cnt.innerHTML = parsedRows.length ? ('Siap mengimpor <strong>' + parsedRows.length + ' siswa</strong> (NIS sama diperbarui otomatis)') : 'Belum ada baris valid (wajib kolom NIS & Nama Lengkap)';
          if (!parsedRows.length) { prev.innerHTML = ''; return; }
          var contoh = parsedRows.slice(0, 5).map(function (r) {
            return '<tr><td class="num-tab">' + esc(r.nis) + '</td><td>' + esc(r.nama_lengkap) + '</td><td>' + esc(r.jenis_kelamin) + '</td><td>' + esc(r.nama_ayah || r.nama_ibu || '-') + '</td><td>' + esc(r.no_hp_wali || '-') + '</td></tr>';
          }).join('');
          prev.innerHTML = '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>NIS</th><th>Nama Siswa</th><th>L/P</th><th>Orang Tua</th><th>No HP Wali</th></tr></thead><tbody>' + contoh + '</tbody></table></div>' +
            (parsedRows.length > 5 ? '<div class="muted" style="font-size:12px;margin-top:4px">...dan ' + (parsedRows.length - 5) + ' baris lainnya.</div>' : '');
        };

        root.querySelector('#btn-unduh-tpl').onclick = function () {
          XLS.unduhTemplateSiswa(infoKelasAktif().nama_kelas);
          toast('Template Excel siswa berhasil diunduh.', 'ok');
        };
        root.querySelector('#inp-file-xls').onchange = function (e) {
          var f = e.target.files && e.target.files[0]; if (!f) return;
          XLS.bacaFileSiswa(f).then(function (rows) {
            renderPrev(rows);
            toast('Berhasil membaca ' + rows.length + ' baris dari ' + f.name, 'ok');
          }).catch(function (er) { toast(er.message, 'err'); });
        };
        root.querySelector('#ta-xls').addEventListener('input', C.debounce(function (e) {
          renderPrev(XLS.bacaTeksSiswa(e.target.value));
        }, 200));
        root.querySelector('#xls-batal').onclick = tutup;
        root.querySelector('#xls-proses').onclick = function () {
          if (!parsedRows.length) return;
          var btn = root.querySelector('#xls-proses');
          var idKTujuan = root.querySelector('#xls-kelas').value;
          var idKAktif = getKelasAktif();
          btn.disabled = true; btn.textContent = 'Mengimpor...';
          T('siswa.importCsv', { id_kelas: idKTujuan, rows: parsedRows }, { sesudah: [['siswa.list', { id_kelas: idKAktif }], ['dash.data', { id_kelas: idKAktif }]] })
            .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); })
            .catch(function (er) { btn.disabled = false; btn.innerHTML = I('upload', 'ico-sm') + ' Impor ke Buku Induk'; toast(er.message, 'err'); });
        };
      }
    });
  }

  Router.daftar('siswa', {
    judul: 'Buku Induk Siswa',
    kerangka: 'tabel',
    stateAwal: { cari: '', jk: '', status: 'Aktif' },
    muat: function () { return [['siswa.list', { id_kelas: getKelasAktif() }]]; },
    onCariGlobal: function (q) { Router.state('siswa').cari = q; Router.tampilkan({ diam: true }); },
    render: function (ctx) {
      var st = ctx.st, idK = getKelasAktif();
      return Q('siswa.list', { id_kelas: idK }).then(function (list) {
        if (ctx.basi() || !list) return;
        var q = (st.cari || '').toLowerCase();
        var filtered = list.filter(function (s) {
          if (st.jk && s.jenis_kelamin !== st.jk) return false;
          if (st.status && s.status_siswa !== st.status) return false;
          if (q && (s.nama_lengkap + ' ' + s.nis + ' ' + s.nisn + ' ' + s.nama_ayah + ' ' + s.nama_ibu + ' ' + s.nama_wali).toLowerCase().indexOf(q) === -1) return false;
          return true;
        });

        var rowsHtml = filtered.length ? filtered.map(function (s) {
          var ava = s.url_foto ? '<img src="' + esc(s.url_foto) + '" class="foto-thumb" alt="">' : '<div class="foto-thumb">' + esc(inisial(s.nama_lengkap)) + '</div>';
          var ortu = s.nama_ayah || s.nama_ibu || s.nama_wali || '-';
          var pek = s.pekerjaan_ayah || s.pekerjaan_ibu || s.pekerjaan_wali || '';
          var wa = waLink(s.no_hp_wali);
          var stCls = s.status_siswa === 'Aktif' ? 'b-hadir' : (s.status_siswa === 'Lulus' ? 'b-izin' : 'b-sakit');
          return '<tr><td>' + ava + '</td><td class="num-tab"><strong>' + esc(s.nis) + '</strong><div class="muted" style="font-size:11.5px">' + esc(s.nisn || '-') + '</div></td><td><strong>' + esc(s.nama_lengkap) + '</strong> <span class="badge ' + (s.jenis_kelamin === 'L' ? 'b-izin' : 'b-ujian') + '">' + esc(s.jenis_kelamin) + '</span><div class="muted" style="font-size:12px">' + esc((s.tempat_lahir || '') + (s.tanggal_lahir ? ', ' + formatTglIndo(s.tanggal_lahir) : '')) + '</div></td><td><strong>' + esc(ortu) + '</strong>' + (pek ? ' <span class="muted">(' + esc(pek) + ')</span>' : '') + '<div class="muted" style="font-size:12px">' + esc(s.alamat_ortu_wali || s.alamat_siswa || '-') + '</div></td><td>' + (wa ? '<a class="badge b-hadir" style="text-decoration:none" href="' + wa + '" target="_blank" rel="noopener">' + I('phone', 'ico-sm') + esc(s.no_hp_wali) + '</a>' : '<span class="muted">-</span>') + '</td><td><span class="badge ' + stCls + '">' + esc(s.status_siswa) + '</span></td><td><div class="toolbar-grp"><button type="button" class="btn btn-sm" data-view="' + esc(s.id_siswa) + '">' + I(isEditorKelas() ? 'edit' : 'eye', 'ico-sm') + (isEditorKelas() ? ' Edit' : ' Detail') + '</button><button type="button" class="btn btn-icon" data-print-s="' + esc(s.id_siswa) + '" title="Cetak Biodata">' + I('printer', 'ico-sm') + '</button></div></td></tr>';
        }).join('') : '<tr><td colspan="7"><div class="empty-state">' + I('users', 'ico-lg') + '<h3>Belum ada data siswa di ' + esc(infoKelasAktif().nama_kelas) + '</h3><p>Tambahkan biodata siswa baru atau impor langsung dari file Excel.</p>' + (isEditorKelas() ? '<div class="toolbar-grp"><button type="button" class="btn" id="emp-xls-siswa">' + I('upload', 'ico-sm') + ' Impor Excel</button><button type="button" class="btn btn-primary" id="emp-add-siswa">+ Tambah Siswa</button></div>' : '') + '</div></td></tr>';

        ctx.el.innerHTML =
          '<section class="card">' +
            '<div class="toolbar">' +
              '<div class="toolbar-grp">' +
                '<input type="text" id="f-cari-s" value="' + esc(st.cari) + '" placeholder="Cari nama, NIS, orang tua..." style="min-width:190px">' +
                '<select id="f-jk-s"><option value="">Semua L/P</option><option value="L" ' + (st.jk === 'L' ? 'selected' : '') + '>Laki-laki</option><option value="P" ' + (st.jk === 'P' ? 'selected' : '') + '>Perempuan</option></select>' +
                '<select id="f-st-s"><option value="">Semua Status</option>' + ['Aktif', 'Pindah', 'Lulus', 'Keluar'].map(function (x) { return '<option ' + (st.status === x ? 'selected' : '') + '>' + x + '</option>'; }).join('') + '</select>' +
              '</div>' +
              '<div class="toolbar-grp">' +
                '<button type="button" class="btn" id="btn-cetak-induk">' + I('printer', 'ico-sm') + ' Cetak PDF</button>' +
                '<button type="button" class="btn" id="btn-xls-siswa">' + I('download', 'ico-sm') + ' Ekspor Excel</button>' +
                (isEditorKelas() ? '<button type="button" class="btn" id="btn-impor-xls">' + I('upload', 'ico-sm') + ' Impor Excel</button><button type="button" class="btn btn-primary" id="btn-add-siswa">' + I('plus', 'ico-sm') + ' Tambah Siswa</button>' : '') +
              '</div>' +
            '</div>' +
            '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Foto</th><th>NIS / NISN</th><th>Nama Lengkap & L/P</th><th>Orang Tua / Wali & Pekerjaan</th><th>Kontak Wali</th><th>Status</th><th>Aksi</th></tr></thead><tbody>' + rowsHtml + '</tbody></table></div>' +
            '<div class="muted" style="font-size:12.5px;margin-top:10px">Menampilkan <strong>' + filtered.length + '</strong> dari ' + list.length + ' siswa di <strong>' + esc(infoKelasAktif().nama_kelas) + '</strong></div>' +
          '</section>';

        var byId = {}; list.forEach(function (s) { byId[s.id_siswa] = s; });
        ctx.on('input', '#f-cari-s', C.debounce(function (_, i) { st.cari = i.value; Router.tampilkan({ diam: true }); }, 220));
        ctx.on('change', '#f-jk-s', function (_, i) { st.jk = i.value; Router.tampilkan({ diam: true }); });
        ctx.on('change', '#f-st-s', function (_, i) { st.status = i.value; Router.tampilkan({ diam: true }); });
        ctx.on('click', '#btn-add-siswa, #emp-add-siswa', function () { bukaDrawerSiswa(null, false); });
        ctx.on('click', '#btn-impor-xls, #emp-xls-siswa', function () { bukaModalImporExcel(); });
        ctx.on('click', '[data-view]', function (_, b) { bukaDrawerSiswa(byId[b.getAttribute('data-view')], !isEditorKelas()); });
        ctx.on('click', '[data-print-s]', function (_, b) { cetakSatuSiswa(byId[b.getAttribute('data-print-s')]); });
        ctx.on('click', '#btn-cetak-induk', function () {
          var kls = infoKelasAktif(), cfg = pengaturan();
          var tRows = filtered.map(function (s, i) {
            return '<tr><td style="text-align:center">' + (i + 1) + '</td><td>' + esc(s.nis) + '</td><td>' + esc(s.nama_lengkap) + '</td><td style="text-align:center">' + esc(s.jenis_kelamin) + '</td><td>' + esc((s.nama_ayah || s.nama_ibu || '-') + ' (' + (s.pekerjaan_ayah || s.pekerjaan_ibu || '-') + ')') + '</td><td>' + esc(s.alamat_ortu_wali || s.alamat_siswa || '-') + '</td><td>' + esc(s.no_hp_wali || '-') + '</td></tr>';
          }).join('');
          bukaPratinjauCetak('BUKU INDUK & BIODATA SISWA', kls.nama_kelas + ' • Tahun Ajaran ' + (cfg.tahun_ajaran || ''), '<table class="tbl-print"><thead><tr><th>No</th><th>NIS</th><th>Nama Siswa</th><th>L/P</th><th>Orang Tua & Pekerjaan</th><th>Alamat</th><th>No HP Wali</th></tr></thead><tbody>' + tRows + '</tbody></table>');
        });
        ctx.on('click', '#btn-xls-siswa', function () {
          var klsNama = infoKelasAktif().nama_kelas;
          XLS.eksporExcel('Buku-Induk-Siswa-' + klsNama + '.xls',
            ['NIS', 'NISN', 'Nama Lengkap', 'L/P', 'Kelas', 'Tempat Lahir', 'Tanggal Lahir', 'Agama', 'Alamat Siswa', 'Nama Ayah', 'Pekerjaan Ayah', 'Nama Ibu', 'Pekerjaan Ibu', 'Alamat Ortu', 'No HP Wali', 'Status'],
            filtered.map(function (s) { return [s.nis, s.nisn, s.nama_lengkap, s.jenis_kelamin, klsNama, s.tempat_lahir, s.tanggal_lahir, s.agama, s.alamat_siswa, s.nama_ayah, s.pekerjaan_ayah, s.nama_ibu, s.pekerjaan_ibu, s.alamat_ortu_wali, s.no_hp_wali, s.status_siswa]; }),
            'Biodata Siswa'
          );
          toast('Data siswa berhasil diekspor ke Excel (.xls).', 'ok');
        });
      });
    }
  });

  /* ============================================================================
   * 5. BUKU INVENTARIS KELAS
   * ========================================================================== */
  function bukaModalInventaris(item) {
    var b = item || {}, fotoDataUrl = '';
    bukaModal({
      judul: b.kode_barang ? 'Edit Barang Inventaris' : 'Tambah Barang Inventaris',
      body:
        '<form id="form-inv" style="display:grid;gap:12px">' +
          '<div class="field"><label>Kelas (Database Kelas)</label><select name="id_kelas">' + opsiComboKelas(b.id_kelas || getKelasAktif()) + '</select></div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Kode Barang (kosongkan untuk otomatis)</label><input name="kode_barang" value="' + esc(b.kode_barang || '') + '" placeholder="INV-KLS-007"></div>' +
            '<div class="field"><label>Kategori</label><select name="kategori">' + ['Mebel', 'Elektronik', 'Alat Peraga', 'Kebersihan', 'Lainnya'].map(function (k) { return '<option ' + ((b.kategori || 'Mebel') === k ? 'selected' : '') + '>' + k + '</option>'; }).join('') + '</select></div>' +
          '</div>' +
          '<div class="field"><label>Nama Barang / Sarpras *</label><input name="nama_barang" value="' + esc(b.nama_barang || '') + '" required></div>' +
          '<div class="form-grid-2" style="grid-template-columns:1fr 1fr 1fr">' +
            '<div class="field"><label>Kondisi Baik</label><input type="number" min="0" name="jumlah_baik" value="' + esc(b.jumlah_baik != null ? b.jumlah_baik : 1) + '"></div>' +
            '<div class="field"><label>Rusak Ringan</label><input type="number" min="0" name="jumlah_rusak_ringan" value="' + esc(b.jumlah_rusak_ringan || 0) + '"></div>' +
            '<div class="field"><label>Rusak Berat</label><input type="number" min="0" name="jumlah_rusak_berat" value="' + esc(b.jumlah_rusak_berat || 0) + '"></div>' +
          '</div>' +
          '<div class="form-grid-2" style="grid-template-columns:1fr 1fr 1fr">' +
            '<div class="field"><label>Satuan</label><input name="satuan" value="' + esc(b.satuan || 'Unit') + '"></div>' +
            '<div class="field"><label>Sumber Perolehan</label><input name="sumber_perolehan" value="' + esc(b.sumber_perolehan || 'BOS') + '"></div>' +
            '<div class="field"><label>Tahun</label><input type="number" name="tahun_perolehan" value="' + esc(b.tahun_perolehan || new Date().getFullYear()) + '"></div>' +
          '</div>' +
          '<div class="field"><label>Keterangan / Catatan Kondisi</label><textarea name="keterangan" rows="2">' + esc(b.keterangan || '') + '</textarea></div>' +
          '<label class="dropzone">' + I('camera') + ' <div><strong>Unggah Foto Kondisi Barang</strong><div class="muted" style="font-size:12px">Otomatis dikompresi &lt; 250 KB</div></div><input type="file" accept="image/*" id="inp-foto-inv" class="sr-only"></label>' +
        '</form>',
      foot: '<button type="button" class="btn" id="inv-batal">Batal</button><button type="button" class="btn btn-primary" id="inv-simpan">' + I('save', 'ico-sm') + ' Simpan Barang</button>',
      onMount: function (root, tutup) {
        root.querySelector('#inv-batal').onclick = tutup;
        root.querySelector('#inp-foto-inv').onchange = function (e) {
          var f = e.target.files && e.target.files[0]; if (!f) return;
          C.kompresGambar(f, 800, 0.75).then(function (d) { fotoDataUrl = d; toast('Foto barang siap disimpan.', 'ok'); }).catch(function (er) { toast(er.message, 'err'); });
        };
        root.querySelector('#inv-simpan').onclick = function () {
          var fd = new FormData(root.querySelector('#form-inv'));
          var payload = { kode_lama: b.kode_barang || '', url_foto: b.url_foto || '', foto_data_url: fotoDataUrl };
          fd.forEach(function (v, k) { payload[k] = v; });
          var idK = getKelasAktif();
          T('inventaris.save', payload, { sesudah: [['inventaris.list', { id_kelas: idK }], ['dash.data', { id_kelas: idK }]] })
            .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); })
            .catch(function (er) { toast(er.message, 'err'); });
        };
      }
    });
  }

  function bukaModalLaporKerusakan(list) {
    if (!list.length) { toast('Belum ada data barang inventaris di kelas ini.', 'warn'); return; }
    bukaModal({
      judul: 'Lapor Kondisi / Kerusakan Sarpras',
      sub: 'Catatan akan tercatat bersama nama pelapor dan tanggal hari ini',
      body:
        '<div class="field"><label>Pilih Barang</label><select id="lapor-kode">' +
          list.map(function (b) { return '<option value="' + esc(b.kode_barang) + '">' + esc(b.kode_barang + ' — ' + b.nama_barang) + '</option>'; }).join('') +
        '</select></div>' +
        '<div class="field"><label>Detail Laporan Kerusakan *</label><textarea id="lapor-cat" rows="3" placeholder="Contoh: 1 engsel pintu lemari longgar"></textarea></div>',
      foot: '<button type="button" class="btn" id="lp-batal">Batal</button><button type="button" class="btn btn-danger" id="lp-kirim">Kirim Laporan</button>',
      onMount: function (root, tutup) {
        root.querySelector('#lp-batal').onclick = tutup;
        root.querySelector('#lp-kirim').onclick = function () {
          var kode = root.querySelector('#lapor-kode').value, cat = root.querySelector('#lapor-cat').value.trim();
          if (!cat) { toast('Isi catatan kerusakan terlebih dahulu.', 'warn'); return; }
          T('inventaris.lapor', { kode_barang: kode, catatan: cat }, { sesudah: [['inventaris.list', { id_kelas: getKelasAktif() }]] })
            .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); })
            .catch(function (er) { toast(er.message, 'err'); });
        };
      }
    });
  }

  Router.daftar('inventaris', {
    judul: 'Buku Inventaris Kelas',
    kerangka: 'tabel',
    stateAwal: { cari: '', kategori: '', hanyaRusak: false },
    muat: function () { return [['inventaris.list', { id_kelas: getKelasAktif() }]]; },
    onCariGlobal: function (q) { Router.state('inventaris').cari = q; Router.tampilkan({ diam: true }); },
    render: function (ctx) {
      var st = ctx.st, idK = getKelasAktif();
      return Q('inventaris.list', { id_kelas: idK }).then(function (list) {
        if (ctx.basi() || !list) return;
        var totBaik = 0, totRR = 0, totRB = 0;
        list.forEach(function (b) { totBaik += Number(b.jumlah_baik || 0); totRR += Number(b.jumlah_rusak_ringan || 0); totRB += Number(b.jumlah_rusak_berat || 0); });
        var q = (st.cari || '').toLowerCase();
        var filtered = list.filter(function (b) {
          if (st.kategori && b.kategori !== st.kategori) return false;
          if (st.hanyaRusak && (Number(b.jumlah_rusak_ringan || 0) + Number(b.jumlah_rusak_berat || 0)) === 0) return false;
          if (q && (b.kode_barang + ' ' + b.nama_barang + ' ' + b.keterangan).toLowerCase().indexOf(q) === -1) return false;
          return true;
        });

        var rowsHtml = filtered.length ? filtered.map(function (b) {
          var img = b.url_foto ? '<img src="' + esc(b.url_foto) + '" class="foto-thumb" alt="">' : '<div class="foto-thumb">' + I('archive', 'ico-sm') + '</div>';
          return '<tr><td><div style="display:flex;align-items:center;gap:10px">' + img + '<div><div class="num-tab muted" style="font-size:11.5px;font-weight:600">' + esc(b.kode_barang) + '</div><strong>' + esc(b.nama_barang) + '</strong>' + (b.keterangan ? '<div class="muted" style="font-size:12px">' + esc(b.keterangan) + '</div>' : '') + '</div></div></td><td><span class="badge b-izin">' + esc(b.kategori) + '</span></td><td><div class="toolbar-grp"><span class="badge b-hadir">Baik: ' + b.jumlah_baik + '</span><span class="badge b-sakit">RR: ' + b.jumlah_rusak_ringan + '</span><span class="badge b-alfa">RB: ' + b.jumlah_rusak_berat + '</span></div></td><td>' + esc(b.sumber_perolehan + ' ' + b.tahun_perolehan) + '</td><td class="num-tab">' + esc(formatTglIndo(b.tanggal_cek)) + '</td><td><div class="toolbar-grp">' +
            (isEditorKelas()
              ? '<button type="button" class="btn btn-sm" data-edit-inv="' + esc(b.kode_barang) + '">Update Kondisi</button><button type="button" class="btn btn-icon btn-danger-outline" data-del-inv="' + esc(b.kode_barang) + '" title="Hapus">' + I('trash', 'ico-sm') + '</button>'
              : '<button type="button" class="btn btn-sm btn-danger-outline" data-lapor-one="' + esc(b.kode_barang) + '">Lapor</button>') +
          '</div></td></tr>';
        }).join('') : '<tr><td colspan="6"><div class="empty-state">' + I('archive', 'ico-lg') + '<h3>Belum ada inventaris di ' + esc(infoKelasAktif().nama_kelas) + '</h3><p>Tambahkan sarana dan prasarana ruang kelas.</p></div></td></tr>';

        ctx.el.innerHTML =
          '<div class="kpi-grid-3"><div class="kpi-card"><div class="kpi-top"><span class="kpi-label">Total Aset</span><span class="kpi-ico">' + I('archive') + '</span></div><div class="kpi-val num-tab">' + (totBaik + totRR + totRB) + ' Unit</div></div><div class="kpi-card"><div class="kpi-top"><span class="kpi-label">Kondisi Baik</span><span class="kpi-ico">' + I('check-circle') + '</span></div><div class="kpi-val hijau num-tab">' + totBaik + ' Unit</div></div><div class="kpi-card kpi-crimson"><div class="kpi-top"><span class="kpi-label">Perlu Perbaikan (RR + RB)</span><span class="kpi-ico">' + I('wrench') + '</span></div><div class="kpi-val merah num-tab">' + (totRR + totRB) + ' Unit</div></div></div>' +
          '<section class="card"><div class="toolbar"><div class="toolbar-grp"><input type="text" id="f-cari-i" value="' + esc(st.cari) + '" placeholder="Cari kode atau nama barang..." style="min-width:190px"><select id="f-kat-i"><option value="">Semua Kategori</option>' + ['Mebel', 'Elektronik', 'Alat Peraga', 'Kebersihan', 'Lainnya'].map(function (k) { return '<option ' + (st.kategori === k ? 'selected' : '') + '>' + k + '</option>'; }).join('') + '</select><button type="button" class="btn btn-sm ' + (st.hanyaRusak ? 'btn-danger' : '') + '" id="btn-f-rusak">● Hanya yang Rusak</button></div><div class="toolbar-grp"><button type="button" class="btn" id="btn-cetak-kir">' + I('printer', 'ico-sm') + ' Cetak KIR (PDF)</button><button type="button" class="btn btn-danger-outline" id="btn-lapor-inv">' + I('alert-triangle', 'ico-sm') + ' Lapor Kerusakan</button>' + (isEditorKelas() ? '<button type="button" class="btn btn-primary" id="btn-add-inv">' + I('plus', 'ico-sm') + ' Tambah Barang</button>' : '') + '</div></div>' +
          '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Barang</th><th>Kategori</th><th>Kondisi (Baik / RR / RB)</th><th>Sumber & Tahun</th><th>Cek Terakhir</th><th>Aksi</th></tr></thead><tbody>' + rowsHtml + '</tbody></table></div></section>';

        var byKode = {}; list.forEach(function (b) { byKode[b.kode_barang] = b; });
        ctx.on('input', '#f-cari-i', C.debounce(function (_, i) { st.cari = i.value; Router.tampilkan({ diam: true }); }, 220));
        ctx.on('change', '#f-kat-i', function (_, i) { st.kategori = i.value; Router.tampilkan({ diam: true }); });
        ctx.on('click', '#btn-f-rusak', function () { st.hanyaRusak = !st.hanyaRusak; Router.tampilkan({ diam: true }); });
        ctx.on('click', '#btn-add-inv', function () { bukaModalInventaris(null); });
        ctx.on('click', '#btn-lapor-inv', function () { bukaModalLaporKerusakan(list); });
        ctx.on('click', '[data-lapor-one]', function (_, b) { bukaModalLaporKerusakan([byKode[b.getAttribute('data-lapor-one')]]); });
        ctx.on('click', '[data-edit-inv]', function (_, b) { bukaModalInventaris(byKode[b.getAttribute('data-edit-inv')]); });
        ctx.on('click', '[data-del-inv]', function (_, b) {
          var kode = b.getAttribute('data-del-inv');
          if (!confirm('Hapus barang inventaris ' + kode + '?')) return;
          T('inventaris.delete', { kode_barang: kode }, { sesudah: [['inventaris.list', { id_kelas: idK }], ['dash.data', { id_kelas: idK }]] })
            .then(function (r) { toast(r.message, 'ok'); Router.tampilkan({ diam: true }); })
            .catch(function (er) { toast(er.message, 'err'); });
        });
        ctx.on('click', '#btn-cetak-kir', function () {
          var kls = infoKelasAktif(), cfg = pengaturan();
          var tRows = filtered.map(function (b, i) {
            var tot = Number(b.jumlah_baik || 0) + Number(b.jumlah_rusak_ringan || 0) + Number(b.jumlah_rusak_berat || 0);
            return '<tr><td style="text-align:center">' + (i + 1) + '</td><td>' + esc(b.kode_barang) + '</td><td>' + esc(b.nama_barang) + '</td><td>' + esc(b.kategori) + '</td><td style="text-align:center">' + tot + ' ' + esc(b.satuan) + '</td><td style="text-align:center">' + b.jumlah_baik + '</td><td style="text-align:center">' + b.jumlah_rusak_ringan + '</td><td style="text-align:center">' + b.jumlah_rusak_berat + '</td><td>' + esc(b.keterangan || '-') + '</td></tr>';
          }).join('');
          bukaPratinjauCetak('KARTU INVENTARIS RUANGAN (KIR)', kls.nama_kelas + ' • Tahun Ajaran ' + (cfg.tahun_ajaran || ''), '<table class="tbl-print"><thead><tr><th>No</th><th>Kode</th><th>Nama Barang</th><th>Kategori</th><th>Jumlah</th><th>Baik</th><th>RR</th><th>RB</th><th>Keterangan</th></tr></thead><tbody>' + tRows + '</tbody></table>');
        });
      });
    }
  });

  /* ============================================================================
   * 6. KALENDER PENDIDIKAN & ANALISIS MINGGU EFEKTIF (AME)
   * ========================================================================== */
  function bukaModalAgenda(agenda, defaultTanggal, semesterAktif) {
    var a = agenda || {}, kurangi = String(a.kurangi_minggu_efektif || '').toUpperCase() === 'TRUE';
    bukaModal({
      judul: a.id_agenda ? 'Edit Agenda Kalender Pendidikan' : 'Tambah Agenda Kalender Pendidikan',
      body:
        '<form id="form-ag" style="display:grid;gap:12px">' +
          '<div class="field"><label>Nama Agenda / Libur / Ujian *</label><input name="nama_agenda" value="' + esc(a.nama_agenda || '') + '" required></div>' +
          '<div class="form-grid-2"><div class="field"><label>Tanggal Mulai *</label><input type="date" name="tanggal_mulai" value="' + esc(a.tanggal_mulai || defaultTanggal || hariIni()) + '" required></div><div class="field"><label>Tanggal Selesai</label><input type="date" name="tanggal_selesai" value="' + esc(a.tanggal_selesai || defaultTanggal || hariIni()) + '"></div></div>' +
          '<div class="form-grid-2"><div class="field"><label>Kategori</label><select name="kategori">' + ['Hari Belajar Efektif', 'Libur Nasional', 'Libur Sekolah', 'Jadwal Ujian', 'Kegiatan Sekolah'].map(function (k) { return '<option ' + ((a.kategori || 'Kegiatan Sekolah') === k ? 'selected' : '') + '>' + k + '</option>'; }).join('') + '</select></div><div class="field"><label>Semester</label><select name="semester"><option value="Ganjil" ' + ((a.semester || semesterAktif) === 'Ganjil' ? 'selected' : '') + '>Ganjil</option><option value="Genap" ' + ((a.semester || semesterAktif) === 'Genap' ? 'selected' : '') + '>Genap</option></select></div></div>' +
          '<div class="form-grid-2"><div class="field"><label><input type="checkbox" name="kurangi_minggu_efektif" ' + (kurangi ? 'checked' : '') + '> Mengurangi Minggu Efektif</label></div><div class="field"><label>Bobot Minggu Tidak Efektif</label><input type="number" step="0.5" min="0" max="5" name="jumlah_minggu_tidak_efektif" value="' + esc(a.jumlah_minggu_tidak_efektif || 1) + '"></div></div>' +
          '<div class="field"><label>Keterangan</label><textarea name="keterangan" rows="2">' + esc(a.keterangan || '') + '</textarea></div></form>',
      foot: '<div>' + (a.id_agenda ? '<button type="button" class="btn btn-danger-outline btn-sm" id="ag-hapus">Hapus</button>' : '') + '</div><div class="toolbar-grp"><button type="button" class="btn" id="ag-batal">Batal</button><button type="button" class="btn btn-primary" id="ag-simpan">' + I('save', 'ico-sm') + ' Simpan Agenda</button></div>',
      onMount: function (root, tutup) {
        root.querySelector('#ag-batal').onclick = tutup;
        var bh = root.querySelector('#ag-hapus');
        if (bh) bh.onclick = function () {
          if (!confirm('Hapus agenda "' + a.nama_agenda + '"?')) return;
          T('kalender.delete', { id_agenda: a.id_agenda }, { sesudah: [['kalender.list', { semester: semesterAktif }], ['dash.data', { id_kelas: getKelasAktif() }]] })
            .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); }).catch(function (er) { toast(er.message, 'err'); });
        };
        root.querySelector('#ag-simpan').onclick = function () {
          var form = root.querySelector('#form-ag'), fd = new FormData(form);
          var payload = { id_agenda: a.id_agenda || '', kurangi_minggu_efektif: form.querySelector('[name="kurangi_minggu_efektif"]').checked };
          fd.forEach(function (v, k) { if (k !== 'kurangi_minggu_efektif') payload[k] = v; });
          T('kalender.save', payload, { sesudah: [['kalender.list', { semester: payload.semester }], ['dash.data', { id_kelas: getKelasAktif() }]] })
            .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); }).catch(function (er) { toast(er.message, 'err'); });
        };
      }
    });
  }

  Router.daftar('kalender', {
    judul: 'Kalender Pendidikan & AME',
    kerangka: 'tabel',
    stateAwal: { semester: '', pola: 5, bulan: 7 },
    muat: function (st) {
      var cfg = pengaturan();
      return [['kalender.list', { semester: st.semester || cfg.semester_aktif || 'Ganjil', pola_hari_sekolah: st.pola || Number(cfg.pola_hari_sekolah || 5) }]];
    },
    render: function (ctx) {
      var st = ctx.st, cfg = pengaturan();
      if (!st.semester) st.semester = cfg.semester_aktif || 'Ganjil';
      if (!st.pola) st.pola = Number(cfg.pola_hari_sekolah || 5);
      var months = st.semester === 'Genap' ? [1, 2, 3, 4, 5, 6] : [7, 8, 9, 10, 11, 12];
      if (months.indexOf(Number(st.bulan)) === -1) st.bulan = months[0];

      return Q('kalender.list', { semester: st.semester, pola_hari_sekolah: st.pola }).then(function (data) {
        if (ctx.basi() || !data) return;
        var ame = data.ame, year = ame.tahun_kalender, m = Number(st.bulan);
        var firstDay = new Date(year, m - 1, 1).getDay(), offsetSenin = (firstDay + 6) % 7, daysInMonth = new Date(year, m, 0).getDate();
        var cells = '';
        for (var e = 0; e < offsetSenin; e++) cells += '<div class="cal-cell empty"></div>';
        for (var d = 1; d <= daysInMonth; d++) {
          var iso = year + '-' + String(m).padStart(2, '0') + '-' + String(d).padStart(2, '0');
          var isSun = new Date(year, m - 1, d).getDay() === 0;
          var chips = data.agenda.filter(function (ag) { return iso >= ag.tanggal_mulai && iso <= (ag.tanggal_selesai || ag.tanggal_mulai); }).slice(0, 2).map(function (ag) {
            var cls = ag.kategori === 'Jadwal Ujian' ? 'b-ujian' : (ag.kategori.indexOf('Libur') > -1 ? 'b-alfa' : 'b-izin');
            return '<div class="cal-chip ' + cls + '" title="' + esc(ag.nama_agenda) + '">' + esc(ag.nama_agenda) + '</div>';
          }).join('');
          cells += '<div class="cal-cell ' + (isSun ? 'sun' : '') + '" data-tgl-cal="' + iso + '"><span class="cal-day num-tab">' + d + '</span>' + chips + '</div>';
        }
        var ameRows = ame.rincian.map(function (r) {
          return '<tr><td><strong>' + esc(r.nama_bulan) + '</strong></td><td class="num-tab" style="text-align:center">' + r.jumlah_minggu + '</td><td class="num-tab" style="text-align:center;color:var(--alfa-fg);font-weight:700">' + r.minggu_tidak_efektif + '</td><td class="num-tab" style="text-align:center;color:var(--hadir-fg);font-weight:700">' + r.minggu_efektif + '</td><td class="num-tab" style="text-align:center;font-weight:700">' + r.hari_efektif + '</td><td style="font-size:12px" class="muted">' + esc(r.keterangan) + '</td></tr>';
        }).join('');
        var agendaTimeline = data.agenda.length ? data.agenda.map(function (ag) {
          var cls = ag.kategori === 'Jadwal Ujian' ? 'b-ujian' : (ag.kategori.indexOf('Libur') > -1 ? 'b-alfa' : 'b-izin');
          return '<div class="agenda-item"><div><strong>' + esc(ag.nama_agenda) + '</strong><div class="muted" style="font-size:12px">' + esc(formatTglIndo(ag.tanggal_mulai) + (ag.tanggal_selesai && ag.tanggal_selesai !== ag.tanggal_mulai ? ' s.d. ' + formatTglIndo(ag.tanggal_selesai) : '')) + '</div></div><div class="toolbar-grp"><span class="badge ' + cls + '">' + esc(ag.kategori) + '</span>' + (isEditorKelas() ? '<button type="button" class="btn btn-sm" data-edit-ag="' + esc(ag.id_agenda) + '">Edit</button>' : '') + '</div></div>';
        }).join('') : '<div class="muted" style="padding:8px 0">Belum ada agenda di semester ini.</div>';

        ctx.el.innerHTML =
          '<div class="toolbar"><div class="toolbar-grp"><div class="role-seg" style="margin:0;width:auto"><button type="button" class="' + (st.semester === 'Ganjil' ? 'aktif' : '') + '" data-ksem="Ganjil">Semester Ganjil</button><button type="button" class="' + (st.semester === 'Genap' ? 'aktif' : '') + '" data-ksem="Genap">Semester Genap</button></div><div class="role-seg" style="margin:0;width:auto"><button type="button" class="' + (st.pola === 5 ? 'aktif' : '') + '" data-kpola="5">5 Hari</button><button type="button" class="' + (st.pola === 6 ? 'aktif' : '') + '" data-kpola="6">6 Hari</button></div></div><div class="toolbar-grp">' + (isEditorKelas() ? '<button type="button" class="btn btn-primary" id="btn-add-ag">' + I('plus', 'ico-sm') + ' Tambah Agenda</button>' : '') + '<button type="button" class="btn" id="btn-cetak-ame">' + I('printer', 'ico-sm') + ' Cetak PDF AME</button><button type="button" class="btn" id="btn-xls-ame">' + I('download', 'ico-sm') + ' Ekspor Excel</button></div></div>' +
          '<div class="grid-kal"><section class="card"><div class="card-head"><div><h2 class="card-title" style="font-family:var(--f-serif);font-size:21px">' + esc(NAMA_BULAN[m] + ' ' + year) + '</h2><p class="card-sub">' + (isEditorKelas() ? 'Klik tanggal untuk menambah agenda' : 'Jadwal belajar, libur, dan ujian') + '</p></div><div class="month-pills">' + months.map(function (mm) { return '<button type="button" class="month-pill ' + (mm === m ? 'aktif' : '') + '" data-kbln="' + mm + '">' + BULAN_SINGKAT[mm] + '</button>'; }).join('') + '</div></div><div class="cal-grid">' + ['Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab', 'Min'].map(function (h, i) { return '<div class="cal-head ' + (i === 6 ? 'sun' : '') + '">' + h + '</div>'; }).join('') + cells + '</div><div style="margin-top:16px"><h3 class="card-title" style="font-size:14.5px;margin-bottom:8px">Daftar Agenda Semester ' + esc(st.semester) + '</h3><div class="agenda-list">' + agendaTimeline + '</div></div></section>' +
          '<section class="card"><div class="card-head"><div><h2 class="card-title" style="font-family:var(--f-serif);font-size:21px">Analisis Minggu Efektif</h2><p class="card-sub">Otomatis sesuai kalender & pola ' + st.pola + ' hari sekolah</p></div></div><div class="ame-kpis"><div class="ame-box"><div class="lbl">Total Minggu</div><div class="val num-tab">' + ame.ringkasan.total_minggu + '</div></div><div class="ame-box" style="background:var(--alfa-bg)"><div class="lbl" style="color:var(--alfa-fg)">Minggu Tdk Efektif</div><div class="val num-tab" style="color:var(--alfa-fg)">' + ame.ringkasan.minggu_tidak_efektif + '</div></div><div class="ame-box" style="background:var(--hadir-bg)"><div class="lbl" style="color:var(--hadir-fg)">Minggu Efektif</div><div class="val num-tab" style="color:var(--hadir-fg)">' + ame.ringkasan.minggu_efektif + '</div></div><div class="ame-box" style="background:var(--izin-bg)"><div class="lbl" style="color:var(--primary)">Hari Belajar Efektif</div><div class="val num-tab" style="color:var(--primary)">' + ame.ringkasan.hari_efektif + '</div></div></div><div class="tbl-wrap"><table class="tbl"><thead><tr><th>Bulan</th><th style="text-align:center">Minggu</th><th style="text-align:center">Tdk Efektif</th><th style="text-align:center">Efektif</th><th style="text-align:center">HBE</th><th>Keterangan</th></tr></thead><tbody>' + ameRows + '</tbody><tfoot><tr><td>Total</td><td class="num-tab" style="text-align:center">' + ame.ringkasan.total_minggu + '</td><td class="num-tab" style="text-align:center">' + ame.ringkasan.minggu_tidak_efektif + '</td><td class="num-tab" style="text-align:center">' + ame.ringkasan.minggu_efektif + '</td><td class="num-tab" style="text-align:center">' + ame.ringkasan.hari_efektif + '</td><td>' + esc(st.semester + ' ' + ame.tahun_ajaran) + '</td></tr></tfoot></table></div></section></div>';

        var agById = {}; data.agenda.forEach(function (a) { agById[a.id_agenda] = a; });
        ctx.on('click', '[data-ksem]', function (_, b) { st.semester = b.getAttribute('data-ksem'); Router.tampilkan(); });
        ctx.on('click', '[data-kpola]', function (_, b) { st.pola = Number(b.getAttribute('data-kpola')); Router.tampilkan(); });
        ctx.on('click', '[data-kbln]', function (_, b) { st.bulan = Number(b.getAttribute('data-kbln')); Router.tampilkan({ diam: true }); });
        ctx.on('click', '#btn-add-ag', function () { bukaModalAgenda(null, '', st.semester); });
        ctx.on('click', '[data-tgl-cal]', function (_, cell) { if (isEditorKelas()) bukaModalAgenda(null, cell.getAttribute('data-tgl-cal'), st.semester); });
        ctx.on('click', '[data-edit-ag]', function (_, b) { bukaModalAgenda(agById[b.getAttribute('data-edit-ag')], '', st.semester); });
        ctx.on('click', '#btn-cetak-ame', function () {
          var tRows = ame.rincian.map(function (r, i) {
            return '<tr><td style="text-align:center">' + (i + 1) + '</td><td>' + esc(r.nama_bulan) + '</td><td style="text-align:center">' + r.jumlah_minggu + '</td><td style="text-align:center">' + r.minggu_tidak_efektif + '</td><td style="text-align:center">' + r.minggu_efektif + '</td><td style="text-align:center">' + r.hari_efektif + '</td><td>' + esc(r.keterangan) + '</td></tr>';
          }).join('') + '<tr><th colspan="2">Jumlah Total</th><th>' + ame.ringkasan.total_minggu + '</th><th>' + ame.ringkasan.minggu_tidak_efektif + '</th><th>' + ame.ringkasan.minggu_efektif + '</th><th>' + ame.ringkasan.hari_efektif + '</th><th>Pola ' + st.pola + ' Hari Sekolah</th></tr>';
          bukaPratinjauCetak('ANALISIS MINGGU EFEKTIF & HARI BELAJAR EFEKTIF', infoKelasAktif().nama_kelas + ' • Semester ' + st.semester + ' Tahun Ajaran ' + ame.tahun_ajaran, '<table class="tbl-print"><thead><tr><th>No</th><th>Bulan</th><th>Jml Minggu</th><th>Minggu Tdk Efektif</th><th>Minggu Efektif</th><th>Hari Belajar Efektif</th><th>Keterangan</th></tr></thead><tbody>' + tRows + '</tbody></table>');
        });
        ctx.on('click', '#btn-xls-ame', function () {
          XLS.eksporExcel('Analisis-Minggu-Efektif-' + st.semester + '.xls',
            ['Bulan', 'Jumlah Minggu', 'Minggu Tidak Efektif', 'Minggu Efektif', 'Hari Belajar Efektif', 'Keterangan'],
            ame.rincian.map(function (r) { return [r.nama_bulan, r.jumlah_minggu, r.minggu_tidak_efektif, r.minggu_efektif, r.hari_efektif, r.keterangan]; })
          );
          toast('Tabel Analisis Minggu Efektif diekspor ke Excel.', 'ok');
        });
      });
    }
  });

  /* ============================================================================
   * 7. PENGATURAN KHUSUS ADMIN / OPERATOR UTAMA (5 TAB LENGKAP)
   *    1) Kop Surat 3 Baris + Alamat + Upload Logo dari Laptop
   *    2) Manajemen Pengguna (Lapis 1 Admin Operator; Lapis 2 Guru Kelas & Mapel)
   *    3) Database Guru (Master Guru -> Combo Box)
   *    4) Database Kelas (Master Kelas -> Combo Box)
   *    5) Migrasi Database (Dry-Run & Delta-Sync)
   * ========================================================================== */
  function bukaModalPengguna(user) {
    var u = user || {};
    var guruMap = {}; masterGuru().forEach(function (g) { guruMap[g.id_guru] = g; });
    bukaModal({
      judul: u.id_pengguna ? 'Edit Akun Pengguna' : 'Tambah Akun Pengguna Baru',
      sub: 'Lapis 1: Admin / Operator Utama • Lapis 2: Guru Kelas & Guru Bidang Studi',
      body:
        '<form id="form-usr" style="display:grid;gap:12px">' +
          '<div class="field"><label>Ambil dari Database Guru (Combo Box — opsional)</label><select name="id_guru" id="usr-pick-guru">' + opsiComboGuru(u.id_guru, '-- Pilih Guru untuk isi otomatis (atau ketik manual) --') + '</select></div>' +
          '<div class="field"><label>Nama Lengkap & Gelar *</label><input name="nama_lengkap" id="usr-nama" value="' + esc(u.nama_lengkap || '') + '" required></div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Username / Email Login *</label><input name="username_email" value="' + esc(u.username_email || '') + '" required></div>' +
            '<div class="field"><label>Lapis Peran (RBAC)</label><select name="peran" id="usr-peran">' +
              '<option value="ADMIN_OPERATOR" ' + (u.peran === 'ADMIN_OPERATOR' ? 'selected' : '') + '>Lapis 1 — Admin / Operator Utama</option>' +
              '<option value="GURU_KELAS" ' + (u.peran === 'GURU_KELAS' ? 'selected' : '') + '>Lapis 2 — Guru Kelas (Wali Kelas)</option>' +
              '<option value="GURU_MAPEL" ' + ((!u.peran || u.peran === 'GURU_MAPEL') ? 'selected' : '') + '>Lapis 2 — Guru Bidang Studi (Mapel)</option>' +
            '</select></div>' +
          '</div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Kelas Ampuan (Combo Box Kelas)</label><select name="id_kelas">' + opsiComboKelas(u.id_kelas, '-- Semua Kelas / Tidak Terikat --') + '</select></div>' +
            '<div class="field"><label>Jabatan / Mata Pelajaran</label><input name="mata_pelajaran" id="usr-mapel" value="' + esc(u.mata_pelajaran || '') + '" placeholder="Mis. Operator / Wali Kelas VI-A / PJOK"></div>' +
          '</div>' +
          '<div class="field"><label>' + (u.id_pengguna ? 'Sandi Baru (kosongkan bila tetap)' : 'Kata Sandi Awal (min 6 karakter) *') + '</label><input type="password" name="sandi" placeholder="Minimal 6 karakter"></div>' +
        '</form>',
      foot: '<button type="button" class="btn" id="usr-batal">Batal</button><button type="button" class="btn btn-primary" id="usr-simpan">' + I('save', 'ico-sm') + ' Simpan Akun</button>',
      onMount: function (root, tutup) {
        root.querySelector('#usr-pick-guru').onchange = function (e) {
          var g = guruMap[e.target.value];
          if (!g) return;
          root.querySelector('#usr-nama').value = g.nama_lengkap || '';
          root.querySelector('#usr-mapel').value = g.mata_pelajaran || g.jabatan || '';
        };
        root.querySelector('#usr-batal').onclick = tutup;
        root.querySelector('#usr-simpan').onclick = function () {
          var fd = new FormData(root.querySelector('#form-usr'));
          var payload = { id_pengguna: u.id_pengguna || '' };
          fd.forEach(function (v, k) { payload[k] = v; });
          T('user.save', payload, { sesudah: [['user.list', {}]] })
            .then(function (r) { toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true }); })
            .catch(function (er) { toast(er.message, 'err'); });
        };
      }
    });
  }

  function bukaModalMasterGuru(g) {
    g = g || {};
    bukaModal({
      judul: g.id_guru ? 'Edit Database Guru' : 'Tambah Guru ke Database',
      sub: 'Data guru ini otomatis muncul di seluruh Combo Box (Wali Kelas, Kepala Sekolah, Akun Pengguna)',
      body:
        '<form id="form-mg" style="display:grid;gap:12px">' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>NIP / NUPTK</label><input name="nip" value="' + esc(g.nip || '') + '" placeholder="19850412 201001 2 015"></div>' +
            '<div class="field"><label>Jabatan</label><select name="jabatan">' + ['Kepala Sekolah', 'Guru Kelas', 'Guru Mapel', 'Operator / TU'].map(function (j) { return '<option ' + ((g.jabatan || 'Guru Kelas') === j ? 'selected' : '') + '>' + j + '</option>'; }).join('') + '</select></div>' +
          '</div>' +
          '<div class="field"><label>Nama Lengkap & Gelar *</label><input name="nama_lengkap" value="' + esc(g.nama_lengkap || '') + '" required></div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Mata Pelajaran / Tugas</label><input name="mata_pelajaran" value="' + esc(g.mata_pelajaran || '') + '" placeholder="Mis. Guru Kelas VI-A / PJOK"></div>' +
            '<div class="field"><label>No. HP / WhatsApp</label><input name="no_hp" value="' + esc(g.no_hp || '') + '" placeholder="0812xxxxxxxx"></div>' +
          '</div>' +
        '</form>',
      foot: '<button type="button" class="btn" id="mg-batal">Batal</button><button type="button" class="btn btn-primary" id="mg-simpan">' + I('save', 'ico-sm') + ' Simpan Guru</button>',
      onMount: function (root, tutup) {
        root.querySelector('#mg-batal').onclick = tutup;
        root.querySelector('#mg-simpan').onclick = function () {
          var fd = new FormData(root.querySelector('#form-mg'));
          var payload = { id_guru: g.id_guru || '' };
          fd.forEach(function (v, k) { payload[k] = v; });
          T('guru.save', payload, { sesudah: [['guru.list', {}], ['auth.boot', {}]] })
            .then(function (r) {
              if (Data.c[Data.kunci('auth.boot', {})]) Sesi.terapkanBoot(Data.c[Data.kunci('auth.boot', {})].d);
              toast(r.message, 'ok'); tutup(); Router.tampilkan({ diam: true });
            }).catch(function (er) { toast(er.message, 'err'); });
        };
      }
    });
  }

  function bukaModalMasterKelas(k) {
    k = k || {};
    var guruMap = {}; masterGuru().forEach(function (g) { guruMap[g.id_guru] = g; });
    bukaModal({
      judul: k.id_kelas ? 'Edit Database Kelas' : 'Tambah Kelas ke Database',
      sub: 'Kelas ini otomatis tersedia pada Combo Box Kelas di seluruh menu',
      body:
        '<form id="form-mk" style="display:grid;gap:12px">' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Nama Kelas *</label><input name="nama_kelas" value="' + esc(k.nama_kelas || '') + '" placeholder="Mis. Kelas VI-A" required></div>' +
            '<div class="field"><label>Tingkat</label><input name="tingkat" value="' + esc(k.tingkat || '') + '" placeholder="Mis. VI / 7 / X"></div>' +
          '</div>' +
          '<div class="field"><label>Wali Kelas (Combo Box dari Database Guru)</label><select name="id_guru_wali" id="mk-wali">' + opsiComboGuru(k.id_guru_wali, '-- Pilih Wali Kelas dari Database Guru --') + '</select></div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Nama Wali Kelas (otomatis/manual)</label><input name="nama_wali_kelas" id="mk-wnama" value="' + esc(k.nama_wali_kelas || '') + '"></div>' +
            '<div class="field"><label>NIP Wali Kelas</label><input name="nip_wali_kelas" id="mk-wnip" value="' + esc(k.nip_wali_kelas || '') + '"></div>' +
          '</div>' +
          '<div class="form-grid-2">' +
            '<div class="field"><label>Tahun Ajaran</label><input name="tahun_ajaran" value="' + esc(k.tahun_ajaran || pengaturan().tahun_ajaran || '2026/2027') + '"></div>' +
            '<div class="field"><label>Ruang Kelas</label><input name="ruang" value="' + esc(k.ruang || '') + '" placeholder="Mis. Ruang 06A"></div>' +
          '</div>' +
        '</form>',
      foot: '<button type="button" class="btn" id="mk-batal">Batal</button><button type="button" class="btn btn-primary" id="mk-simpan">' + I('save', 'ico-sm') + ' Simpan Kelas</button>',
      onMount: function (root, tutup) {
        root.querySelector('#mk-wali').onchange = function (e) {
          var g = guruMap[e.target.value];
          if (!g) return;
          root.querySelector('#mk-wnama').value = g.nama_lengkap || '';
          root.querySelector('#mk-wnip').value = g.nip || '';
        };
        root.querySelector('#mk-batal').onclick = tutup;
        root.querySelector('#mk-simpan').onclick = function () {
          var fd = new FormData(root.querySelector('#form-mk'));
          var payload = { id_kelas: k.id_kelas || '' };
          fd.forEach(function (v, k2) { payload[k2] = v; });
          T('kelas.save', payload, { sesudah: [['kelas.list', {}], ['auth.boot', {}]] })
            .then(function (r) {
              var bHit = Data.c[Data.kunci('auth.boot', {})];
              if (bHit) Sesi.terapkanBoot(bHit.d);
              toast(r.message, 'ok'); tutup(); pasangShell();
            }).catch(function (er) { toast(er.message, 'err'); });
        };
      }
    });
  }

  Router.daftar('pengaturan', {
    judul: 'Pengaturan Sekolah & Master Data',
    kerangka: 'tabel',
    stateAwal: { tab: 'profil', migrasiHasil: null, migrasiUrl: '' },
    muat: function () { return [['pengaturan.get', {}], ['user.list', {}], ['guru.list', {}], ['kelas.list', {}]]; },
    render: function (ctx) {
      var st = ctx.st;
      return Promise.all([Q('pengaturan.get', {}), Q('user.list', {}), Q('guru.list', {}), Q('kelas.list', {})]).then(function (hasil) {
        if (ctx.basi()) return;
        var cfg = hasil[0] || {}, users = hasil[1] || [], gurus = hasil[2] || [], kelasList = hasil[3] || [];

        var tabsHtml =
          '<div class="tabs">' +
            '<button type="button" class="tab-btn ' + (st.tab === 'profil' ? 'aktif' : '') + '" data-ptab="profil">Kop Surat & Logo</button>' +
            '<button type="button" class="tab-btn ' + (st.tab === 'pengguna' ? 'aktif' : '') + '" data-ptab="pengguna">Pengguna (' + users.length + ')</button>' +
            '<button type="button" class="tab-btn ' + (st.tab === 'guru' ? 'aktif' : '') + '" data-ptab="guru">Database Guru (' + gurus.length + ')</button>' +
            '<button type="button" class="tab-btn ' + (st.tab === 'kelas' ? 'aktif' : '') + '" data-ptab="kelas">Database Kelas (' + kelasList.length + ')</button>' +
            '<button type="button" class="tab-btn ' + (st.tab === 'migrasi' ? 'aktif' : '') + '" data-ptab="migrasi">' + I('database', 'ico-sm') + ' Migrasi</button>' +
          '</div>';

        var bodyHtml = '';
        var logoBaruDataUrl = '';
        var hapusLogoFlag = false;

        if (st.tab === 'profil') {
          bodyHtml =
            '<div class="kop-preview-box" id="kop-live-preview">' + renderKopHtml(cfg) + '</div>' +
            '<form id="form-set" style="display:grid;gap:14px">' +
              '<div class="form-section">' +
                '<h3>' + I('school', 'ico-sm') + ' Kop Surat Resmi (3 Baris + Alamat + Logo Sekolah)</h3>' +
                '<div class="form-grid-2">' +
                  '<div class="field"><label>Baris 1 — Kabupaten / Pemerintah Daerah *</label><input name="kop_kabupaten" id="in-kab" value="' + esc(cfg.kop_kabupaten || '') + '" placeholder="PEMERINTAH KABUPATEN ..."></div>' +
                  '<div class="field"><label>Baris 2 — Dinas Pendidikan *</label><input name="kop_dinas" id="in-dinas" value="' + esc(cfg.kop_dinas || '') + '" placeholder="DINAS PENDIDIKAN DAN KEBUDAYAAN"></div>' +
                '</div>' +
                '<div class="form-grid-2">' +
                  '<div class="field"><label>Baris 3 — Nama Sekolah *</label><input name="nama_sekolah" id="in-sek" value="' + esc(cfg.nama_sekolah || '') + '" placeholder="SDN 01 NUSANTARA"></div>' +
                  '<div class="field"><label>Alamat Lengkap Sekolah (di bawah 3 baris kop)</label><input name="alamat_sekolah" id="in-alm" value="' + esc(cfg.alamat_sekolah || '') + '" placeholder="Jl. Pendidikan No. 45, Kec. ..., Telp. ..."></div>' +
                '</div>' +
                '<div class="field"><label>Upload Logo Sekolah dari Laptop (PNG/JPG/WebP)</label>' +
                  '<div class="toolbar-grp">' +
                    '<label class="btn">' + I('upload', 'ico-sm') + ' Pilih Logo dari Laptop<input type="file" accept="image/png,image/jpeg,image/webp" id="inp-logo-sek" class="sr-only"></label>' +
                    (cfg.logo_sekolah ? '<button type="button" class="btn btn-danger-outline btn-sm" id="btn-hapus-logo">Hapus Logo</button>' : '') +
                    '<span class="muted" style="font-size:12px" id="logo-status">' + (cfg.logo_sekolah ? 'Logo sekolah terpasang (otomatis tampil di Kop Surat PDF).' : 'Belum ada logo diunggah.') + '</span>' +
                  '</div>' +
                '</div>' +
              '</div>' +

              '<div class="form-section">' +
                '<h3>' + I('settings', 'ico-sm') + ' Tahun Ajaran, Kelas Default & Penanda Tangan</h3>' +
                '<div class="form-grid-2" style="grid-template-columns:1fr 1fr 1fr">' +
                  '<div class="field"><label>Kelas Default (Combo Box)</label><select name="id_kelas_aktif">' + opsiComboKelas(cfg.id_kelas_aktif) + '</select></div>' +
                  '<div class="field"><label>Tahun Ajaran Aktif</label><input name="tahun_ajaran" value="' + esc(cfg.tahun_ajaran || '') + '"></div>' +
                  '<div class="field"><label>Semester Aktif</label><select name="semester_aktif"><option value="Ganjil" ' + (cfg.semester_aktif === 'Ganjil' ? 'selected' : '') + '>Ganjil</option><option value="Genap" ' + (cfg.semester_aktif === 'Genap' ? 'selected' : '') + '>Genap</option></select></div>' +
                '</div>' +
                '<div class="field"><label>Pilih Kepala Sekolah dari Database Guru (Combo Box)</label><select id="set-pick-kepsek">' + opsiComboGuru('', '-- Pilih dari Database Guru untuk mengisi Nama & NIP --') + '</select></div>' +
                '<div class="form-grid-2">' +
                  '<div class="field"><label>Nama Kepala Sekolah</label><input name="nama_kepsek" id="in-kepsek" value="' + esc(cfg.nama_kepsek || '') + '"></div>' +
                  '<div class="field"><label>NIP Kepala Sekolah</label><input name="nip_kepsek" id="in-nip-kepsek" value="' + esc(cfg.nip_kepsek || '') + '"></div>' +
                '</div>' +
                '<div class="form-grid-2">' +
                  '<div class="field"><label>Kota / Kabupaten Tanda Tangan Surat</label><input name="kota_surat" value="' + esc(cfg.kota_surat || '') + '"></div>' +
                  '<div class="field"><label>Pola Hari Sekolah</label><select name="pola_hari_sekolah"><option value="5" ' + (String(cfg.pola_hari_sekolah) !== '6' ? 'selected' : '') + '>5 Hari (Senin–Jumat)</option><option value="6" ' + (String(cfg.pola_hari_sekolah) === '6' ? 'selected' : '') + '>6 Hari (Senin–Sabtu)</option></select></div>' +
                '</div>' +
              '</div>' +

              '<div class="toolbar">' +
                '<button type="button" class="btn" id="btn-flush-cache">' + I('refresh', 'ico-sm') + ' Bersihkan Cache Server</button>' +
                '<button type="submit" class="btn btn-primary" id="btn-simpan-set">' + I('save', 'ico-sm') + ' Simpan Pengaturan & Kop Surat</button>' +
              '</div>' +
            '</form>';
        } else if (st.tab === 'pengguna') {
          var kMap = {}; kelasList.forEach(function (k) { kMap[k.id_kelas] = k.nama_kelas; });
          var uRows = users.length ? users.map(function (u) {
            var pCls = u.peran === 'ADMIN_OPERATOR' ? 'b-alfa' : (u.peran === 'GURU_KELAS' ? 'b-izin' : 'b-ujian');
            var lapis = u.peran === 'ADMIN_OPERATOR' ? 'Lapis 1 (Utama)' : 'Lapis 2';
            return '<tr><td><strong>' + esc(u.nama_lengkap) + '</strong><div class="muted" style="font-size:11.5px">' + esc(u.mata_pelajaran) + '</div></td><td><code>' + esc(u.username_email) + '</code></td><td><span class="badge ' + pCls + '">' + esc(labelPeran(u.peran)) + '</span><div class="muted" style="font-size:11px;margin-top:2px">' + lapis + '</div></td><td>' + esc(kMap[u.id_kelas] || 'Semua Kelas') + '</td><td><span class="badge ' + (u.status_aktif ? 'b-hadir' : 'b-draft') + '">' + (u.status_aktif ? 'Aktif' : 'Nonaktif') + '</span></td><td><div class="toolbar-grp"><button type="button" class="btn btn-sm" data-edit-u="' + esc(u.id_pengguna) + '">Edit</button><button type="button" class="btn btn-sm" data-reset-u="' + esc(u.id_pengguna) + '">Reset Sandi</button><button type="button" class="btn btn-sm ' + (u.status_aktif ? 'btn-danger-outline' : 'btn-jade') + '" data-tog-u="' + esc(u.id_pengguna) + '">' + (u.status_aktif ? 'Nonaktifkan' : 'Aktifkan') + '</button></div></td></tr>';
          }).join('') : '<tr><td colspan="6"><div class="empty-state"><p>Belum ada akun pengguna terdaftar.</p></div></td></tr>';

          bodyHtml =
            '<div class="toolbar"><span class="muted"><strong>Lapis 1:</strong> Admin / Operator Utama • <strong>Lapis 2:</strong> Guru Kelas & Guru Bidang Studi.</span>' +
              '<button type="button" class="btn btn-primary" id="btn-add-usr">' + I('plus', 'ico-sm') + ' Tambah Pengguna</button></div>' +
            '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Nama & Tugas</th><th>Username</th><th>Peran & Lapis</th><th>Kelas Ampuan</th><th>Status</th><th>Aksi</th></tr></thead><tbody>' + uRows + '</tbody></table></div>';
        } else if (st.tab === 'guru') {
          var gRows = gurus.length ? gurus.map(function (g) {
            return '<tr><td class="num-tab muted">' + esc(g.nip || '-') + '</td><td><strong>' + esc(g.nama_lengkap) + '</strong></td><td><span class="badge b-izin">' + esc(g.jabatan) + '</span></td><td>' + esc(g.mata_pelajaran) + '</td><td class="num-tab">' + esc(g.no_hp || '-') + '</td><td><div class="toolbar-grp"><button type="button" class="btn btn-sm" data-edit-g="' + esc(g.id_guru) + '">Edit</button><button type="button" class="btn btn-icon btn-danger-outline" data-del-g="' + esc(g.id_guru) + '" title="Hapus">' + I('trash', 'ico-sm') + '</button></div></td></tr>';
          }).join('') : '<tr><td colspan="6"><div class="empty-state"><p>Belum ada data di Database Guru.</p></div></td></tr>';

          bodyHtml =
            '<div class="toolbar"><span class="muted">Database master guru sebagai sumber otomatis <strong>Combo Box Guru</strong> di seluruh aplikasi.</span>' +
              '<button type="button" class="btn btn-primary" id="btn-add-guru">' + I('plus', 'ico-sm') + ' Tambah Guru</button></div>' +
            '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>NIP / NUPTK</th><th>Nama Lengkap</th><th>Jabatan</th><th>Mapel / Tugas</th><th>No. HP</th><th>Aksi</th></tr></thead><tbody>' + gRows + '</tbody></table></div>';
        } else if (st.tab === 'kelas') {
          var kRows = kelasList.length ? kelasList.map(function (k) {
            return '<tr><td><strong>' + esc(k.nama_kelas) + '</strong><div class="muted" style="font-size:11.5px">' + esc(k.id_kelas) + '</div></td><td>' + esc(k.tingkat || '-') + '</td><td><strong>' + esc(k.nama_wali_kelas || '-') + '</strong><div class="muted num-tab" style="font-size:11.5px">' + esc(k.nip_wali_kelas || '') + '</div></td><td>' + esc(k.tahun_ajaran) + '</td><td>' + esc(k.ruang || '-') + '</td><td><div class="toolbar-grp"><button type="button" class="btn btn-sm" data-edit-k="' + esc(k.id_kelas) + '">Edit</button><button type="button" class="btn btn-icon btn-danger-outline" data-del-k="' + esc(k.id_kelas) + '" title="Hapus">' + I('trash', 'ico-sm') + '</button></div></td></tr>';
          }).join('') : '<tr><td colspan="6"><div class="empty-state"><p>Belum ada data di Database Kelas.</p></div></td></tr>';

          bodyHtml =
            '<div class="toolbar"><span class="muted">Database master kelas sebagai sumber otomatis <strong>Combo Box Kelas</strong> di bilah atas & formulir.</span>' +
              '<button type="button" class="btn btn-primary" id="btn-add-kelas">' + I('plus', 'ico-sm') + ' Tambah Kelas</button></div>' +
            '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Nama Kelas</th><th>Tingkat</th><th>Wali Kelas & NIP</th><th>Tahun Ajaran</th><th>Ruang</th><th>Aksi</th></tr></thead><tbody>' + kRows + '</tbody></table></div>';
        } else {
          var migRes = st.migrasiHasil;
          var migTbl = migRes
            ? '<div class="alert alert-info" style="margin-top:12px">' + I('info', 'ico-sm') + '<div><strong>' + esc(migRes.nama_sumber) + '</strong> — ' + esc(migRes.message) + '</div></div>' +
              '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Tab Target</th><th>Data Sumber</th><th>Akan/Ditambah</th><th>Diperbarui</th><th>Dilewati</th></tr></thead><tbody>' +
              (migRes.ringkasan || []).map(function (r) {
                return '<tr><td><strong>' + esc(r.tab) + '</strong></td><td class="num-tab">' + r.sumber + '</td><td class="num-tab" style="color:var(--hadir-fg);font-weight:700">+' + r.inserted + '</td><td class="num-tab" style="color:var(--izin-fg);font-weight:700">' + r.updated + '</td><td class="num-tab muted">' + r.skipped + '</td></tr>';
              }).join('') + '</tbody></table></div>' : '';
          bodyHtml =
            '<div class="alert alert-info">' + I('database', 'ico-sm') + '<div><strong>Migrasi & Delta-Sync Aman:</strong> Spreadsheet sumber hanya dibaca (read-only). Gunakan <strong>Pindai (Dry-Run)</strong> terlebih dahulu.</div></div>' +
            '<div class="field" style="margin-bottom:12px"><label for="in-mig-url">URL atau ID Google Spreadsheet Sumber (Lama)</label><input id="in-mig-url" type="text" value="' + esc(st.migrasiUrl) + '" placeholder="https://docs.google.com/spreadsheets/d/..."></div>' +
            '<div class="toolbar-grp"><button type="button" class="btn" id="btn-mig-pindai">' + I('search', 'ico-sm') + ' Pindai (Dry-Run)</button><button type="button" class="btn btn-primary" id="btn-mig-jalan">' + I('database', 'ico-sm') + ' Jalankan Delta-Sync</button></div>' + migTbl;
        }

        ctx.el.innerHTML = '<section class="card">' + tabsHtml + bodyHtml + '</section>';

        var usrMap = {}; users.forEach(function (u) { usrMap[u.id_pengguna] = u; });
        var guruMap = {}; gurus.forEach(function (g) { guruMap[g.id_guru] = g; });
        var kelasMap = {}; kelasList.forEach(function (k) { kelasMap[k.id_kelas] = k; });

        var segarkanPratinjauKop = function () {
          var box = ctx.el.querySelector('#kop-live-preview');
          if (!box) return;
          box.innerHTML = renderKopHtml({
            kop_kabupaten: (ctx.el.querySelector('#in-kab') || {}).value || '',
            kop_dinas: (ctx.el.querySelector('#in-dinas') || {}).value || '',
            nama_sekolah: (ctx.el.querySelector('#in-sek') || {}).value || '',
            alamat_sekolah: (ctx.el.querySelector('#in-alm') || {}).value || '',
            logo_sekolah: hapusLogoFlag ? '' : (logoBaruDataUrl || cfg.logo_sekolah || '')
          });
        };

        ctx.on('click', '[data-ptab]', function (_, b) { st.tab = b.getAttribute('data-ptab'); Router.tampilkan({ diam: true }); });
        ctx.on('input', '#in-kab, #in-dinas, #in-sek, #in-alm', segarkanPratinjauKop);
        ctx.on('change', '#set-pick-kepsek', function (_, sel) {
          var g = guruMap[sel.value];
          if (!g) return;
          ctx.el.querySelector('#in-kepsek').value = g.nama_lengkap || '';
          ctx.el.querySelector('#in-nip-kepsek').value = g.nip || '';
        });
        ctx.on('change', '#inp-logo-sek', function (_, inp) {
          var f = inp.files && inp.files[0]; if (!f) return;
          C.kompresLogo(f, 180).then(function (dUrl) {
            logoBaruDataUrl = dUrl;
            hapusLogoFlag = false;
            var lbl = ctx.el.querySelector('#logo-status');
            if (lbl) lbl.textContent = 'Logo siap disimpan (' + Math.round(dUrl.length / 1024) + ' KB). Klik Simpan Pengaturan.';
            segarkanPratinjauKop();
            toast('Logo sekolah berhasil dimuat dari laptop. Klik Simpan Pengaturan.', 'ok');
          }).catch(function (er) { toast(er.message, 'err'); });
        });
        ctx.on('click', '#btn-hapus-logo', function () {
          logoBaruDataUrl = ''; hapusLogoFlag = true;
          segarkanPratinjauKop();
          toast('Logo akan dihapus saat Anda menekan Simpan Pengaturan.', 'info');
        });

        ctx.on('submit', '#form-set', function (e) {
          e.preventDefault();
          var fd = new FormData(ctx.el.querySelector('#form-set'));
          var payload = {};
          fd.forEach(function (v, k) { payload[k] = v; });
          if (logoBaruDataUrl) payload.logo_data_url = logoBaruDataUrl;
          if (hapusLogoFlag) payload.hapus_logo = true;
          T('pengaturan.save', payload, { sesudah: [['auth.boot', {}], ['pengaturan.get', {}]] })
            .then(function (r) {
              var bHit = Data.c[Data.kunci('auth.boot', {})];
              if (bHit) Sesi.terapkanBoot(bHit.d);
              else if (Sesi.boot) { Sesi.boot.pengaturan = r.pengaturan; Sesi.terapkanBoot(Sesi.boot); }
              toast(r.message, 'ok');
              pasangShell();
            }).catch(function (er) { toast(er.message, 'err'); });
        });

        ctx.on('click', '#btn-flush-cache', function () {
          T('sistem.bersihkanCache', {}).then(function (r) { Data.hapusSemua(); toast(r.message, 'ok'); }).catch(function (er) { toast(er.message, 'err'); });
        });
        ctx.on('click', '#btn-add-usr', function () { bukaModalPengguna(null); });
        ctx.on('click', '[data-edit-u]', function (_, b) { bukaModalPengguna(usrMap[b.getAttribute('data-edit-u')]); });
        ctx.on('click', '[data-tog-u]', function (_, b) {
          T('user.toggle', { id_pengguna: b.getAttribute('data-tog-u') }, { sesudah: [['user.list', {}]] })
            .then(function () { toast('Status akun diperbarui.', 'ok'); Router.tampilkan({ diam: true }); }).catch(function (er) { toast(er.message, 'err'); });
        });
        ctx.on('click', '[data-reset-u]', function (_, b) {
          if (!confirm('Reset sandi akun pengguna ini?')) return;
          T('user.resetPass', { id_pengguna: b.getAttribute('data-reset-u') }).then(function (r) {
            bukaModal({ judul: 'Sandi Baru Berhasil Dibuat', body: '<p>Berikan kata sandi sementara ini kepada pengguna terkait:</p><div class="card" style="text-align:center;font-size:22px;font-weight:700;letter-spacing:.08em">' + esc(r.sandi_baru) + '</div>', foot: '<button type="button" class="btn btn-primary" id="ok-rst">Selesai</button>', onMount: function (root, tutup) { root.querySelector('#ok-rst').onclick = tutup; } });
          }).catch(function (er) { toast(er.message, 'err'); });
        });

        ctx.on('click', '#btn-add-guru', function () { bukaModalMasterGuru(null); });
        ctx.on('click', '[data-edit-g]', function (_, b) { bukaModalMasterGuru(guruMap[b.getAttribute('data-edit-g')]); });
        ctx.on('click', '[data-del-g]', function (_, b) {
          if (!confirm('Hapus guru ini dari Database Guru?')) return;
          T('guru.delete', { id_guru: b.getAttribute('data-del-g') }, { sesudah: [['guru.list', {}], ['auth.boot', {}]] })
            .then(function (r) {
              var bHit = Data.c[Data.kunci('auth.boot', {})]; if (bHit) Sesi.terapkanBoot(bHit.d);
              toast(r.message, 'ok'); Router.tampilkan({ diam: true });
            }).catch(function (er) { toast(er.message, 'err'); });
        });

        ctx.on('click', '#btn-add-kelas', function () { bukaModalMasterKelas(null); });
        ctx.on('click', '[data-edit-k]', function (_, b) { bukaModalMasterKelas(kelasMap[b.getAttribute('data-edit-k')]); });
        ctx.on('click', '[data-del-k]', function (_, b) {
          if (!confirm('Hapus kelas ini dari Database Kelas?')) return;
          T('kelas.delete', { id_kelas: b.getAttribute('data-del-k') }, { sesudah: [['kelas.list', {}], ['auth.boot', {}]] })
            .then(function (r) {
              var bHit = Data.c[Data.kunci('auth.boot', {})]; if (bHit) Sesi.terapkanBoot(bHit.d);
              toast(r.message, 'ok'); pasangShell();
            }).catch(function (er) { toast(er.message, 'err'); });
        });

        ctx.on('click', '#btn-mig-pindai', function () {
          var url = ctx.el.querySelector('#in-mig-url').value.trim(); st.migrasiUrl = url;
          T('migrasi.pindai', { source_id_or_url: url }).then(function (res) { st.migrasiHasil = res; toast(res.message, 'info'); Router.tampilkan({ diam: true }); }).catch(function (er) { toast(er.message, 'err'); });
        });
        ctx.on('click', '#btn-mig-jalan', function () {
          var url = ctx.el.querySelector('#in-mig-url').value.trim(); st.migrasiUrl = url;
          if (!confirm('Jalankan Delta-Sync dari Spreadsheet lama ke database saat ini?')) return;
          T('migrasi.jalankan', { source_id_or_url: url }).then(function (res) { st.migrasiHasil = res; Data.hapusSemua(); toast(res.message, 'ok'); Router.tampilkan({ diam: true }); }).catch(function (er) { toast(er.message, 'err'); });
        });
      });
    }
  });

  /* ============================================================================
   * BOOT APLIKASI (F5 0 MENUNGGU)
   * ========================================================================== */
  Sesi.onBerakhir = tampilkanLogin;
  window.addEventListener('hashchange', function () { if (Sesi.me) Router.tampilkan(); });
  if ('serviceWorker' in navigator && location.protocol.indexOf('http') === 0) {
    navigator.serviceWorker.register('./sw.js').catch(function () { });
  }

  function mulaiAplikasi() {
    if (!Sesi.muat()) { tampilkanLogin(); return; }
    var bootLama = Sesi.bootTersimpan();
    if (bootLama) {
      Sesi.terapkanBoot(bootLama);
      Data.pulihkanSesi();
      pasangShell();
      API.panggil('auth.boot', {}, { diam: true }).then(function (bBaru) {
        if (C.hashData(bBaru) !== C.hashData(bootLama)) { Sesi.terapkanBoot(bBaru); pasangShell(); }
      }).catch(function (er) { if (er && er.code === 'AUTH_REQUIRED') Sesi.berakhir(er.message); });
    } else {
      API.panggil('auth.boot', {}).then(function (b) { Sesi.terapkanBoot(b); pasangShell(); })
        .catch(function () { Sesi.hapus(); tampilkanLogin(); });
    }
  }

  mulaiAplikasi();
})();
