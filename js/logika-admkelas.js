/**
 * Logika_AdmKelas.gs — Logika bisnis murni Adm Kelas v1.1.0
 * Dipakai bersama oleh Server GAS, Mode Demo Peramban, & Uji Node.
 * Mendukung 3 Lapis Peran (ADMIN_OPERATOR utama; GURU_KELAS & GURU_MAPEL lapis kedua),
 * Database Master Guru, Database Master Kelas (combo box), Impor Excel/CSV, & Kop Surat 3 Baris + Logo.
 */

var CC = (typeof CC !== 'undefined') ? CC : {};
CC.A = CC.A || {};
CC.env = CC.env || {};

(function () {
  'use strict';

  var T = (typeof TABS !== 'undefined') ? TABS : {
    PENGATURAN: 'Pengaturan_Kelas',
    PENGGUNA: 'Pengguna',
    MASTER_GURU: 'Master_Guru',
    MASTER_KELAS: 'Master_Kelas',
    SISWA: 'Biodata_Siswa',
    PRESENSI: 'Presensi_Harian',
    INVENTARIS: 'Inventaris_Kelas',
    KALENDER: 'Kalender_Pendidikan',
    ANTRIAN: 'Antrian_Notif',
    AUDIT: 'Log_Audit'
  };

  var R = (typeof ROLES !== 'undefined') ? ROLES : {
    ADMIN_OPERATOR: 'ADMIN_OPERATOR',
    GURU_KELAS: 'GURU_KELAS',
    GURU_MAPEL: 'GURU_MAPEL'
  };

  var ALL_R = [R.ADMIN_OPERATOR, R.GURU_KELAS, R.GURU_MAPEL];
  var EDITOR_R = [R.ADMIN_OPERATOR, R.GURU_KELAS];

  var DEF_SET = (typeof DEFAULT_SETTINGS !== 'undefined') ? DEFAULT_SETTINGS : {
    kop_kabupaten: 'PEMERINTAH KABUPATEN NUSANTARA',
    kop_dinas: 'DINAS PENDIDIKAN DAN KEBUDAYAAN',
    nama_sekolah: 'SDN 01 NUSANTARA',
    alamat_sekolah: 'Jl. Pendidikan No. 45, Kec. Nusantara, Telp. (021) 3901234',
    logo_sekolah: '',
    nama_kelas: 'Kelas VI-A',
    id_kelas_aktif: 'KLS-6A',
    tahun_ajaran: '2026/2027',
    semester_aktif: 'Ganjil',
    pola_hari_sekolah: '5',
    nama_wali_kelas: 'Sari Dewi, S.Pd.',
    nip_wali_kelas: '19850412 201001 2 015',
    nama_kepsek: 'Drs. H. Budi Santoso, M.Pd.',
    nip_kepsek: '19680915 199403 1 008',
    kota_surat: 'Nusantara'
  };

  var NAMA_BULAN = [
    '', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
  ];

  function db() { return CC.env.db; }
  function err(code, msg, fields) {
    if (CC.env.galat) return CC.env.galat(code, msg, fields);
    var e = new Error(msg);
    e.code = code;
    if (fields) e.fields = fields;
    return e;
  }

  function trimStr(v) { return String(v === undefined || v === null ? '' : v).trim(); }
  function numInt(v, def) { var n = parseInt(v, 10); return isNaN(n) || n < 0 ? (def || 0) : n; }
  function numFloat(v, def) { var n = parseFloat(v); return isNaN(n) || n < 0 ? (def || 0) : n; }

  function normalisasiHp(hp) {
    var d = String(hp || '').replace(/[^\d+]/g, '');
    if (!d) return '';
    if (d.indexOf('+62') === 0) d = '0' + d.slice(3);
    else if (d.indexOf('62') === 0 && d.length > 9) d = '0' + d.slice(2);
    else if (d.indexOf('8') === 0) d = '0' + d;
    return d;
  }

  function boolVal(v) {
    if (v === true || v === 1) return true;
    var s = String(v || '').toLowerCase().trim();
    return s === 'true' || s === 'ya' || s === '1' || s === 'yes';
  }

  function safeAll(tab) {
    try { return db().all(tab); } catch (e) { return []; }
  }

  function ambilPetaPengaturan() {
    var out = Object.assign({}, DEF_SET);
    safeAll(T.PENGATURAN).forEach(function (r) {
      if (r.kunci) out[String(r.kunci)] = String(r.nilai === undefined ? '' : r.nilai);
    });
    // Kompatibilitas mundur v1.0.0 (dinas_pendidikan -> kop_dinas)
    if (!out.kop_dinas && out.dinas_pendidikan) out.kop_dinas = out.dinas_pendidikan;
    return out;
  }

  CC.ambilPengaturanPublik = function () {
    var all = ambilPetaPengaturan();
    var out = {};
    var allow = (typeof SETTING_PUBLIK !== 'undefined') ? SETTING_PUBLIK : DEF_SET;
    Object.keys(allow).forEach(function (k) {
      if (all[k] !== undefined) out[k] = all[k];
    });
    return out;
  };

  function resolveKelasAktif(ctx, p, set) {
    var reqK = trimStr(p && p.id_kelas);
    if (ctx && ctx.user && ctx.user.peran === R.GURU_KELAS && ctx.user.id_kelas) {
      return ctx.user.id_kelas; // Guru Kelas fokus pada kelas yang diampu
    }
    if (reqK) return reqK;
    var kelasList = safeAll(T.MASTER_KELAS).filter(function (k) { return boolVal(k.status_aktif); });
    if (set && set.id_kelas_aktif) return set.id_kelas_aktif;
    return kelasList.length ? kelasList[0].id_kelas : '';
  }

  function cocokKelas(rowKelas, filterKelas, defaultKelas) {
    if (!filterKelas || filterKelas === 'ALL') return true;
    var rk = trimStr(rowKelas);
    if (!rk) return !defaultKelas || filterKelas === defaultKelas;
    return rk === filterKelas;
  }

  function catatAudit(ctx, aksi, ringkasan) {
    try {
      db().insert(T.AUDIT, [{
        id: 'AUD-' + CC.env.uuid().slice(0, 8),
        waktu: CC.env.now(),
        pengguna: (ctx.user && ctx.user.nama) || (ctx.user && ctx.user.username) || 'Sistem',
        peran: (ctx.user && ctx.user.peran) || '-',
        aksi: aksi,
        ringkasan: String(ringkasan || '').slice(0, 220)
      }]);
    } catch (e) { /* abaikan bila tab audit belum ada */ }
  }

  function menuUntukPeran(peran) {
    var base = [
      { id: 'dashboard', label: 'Dashboard', ikon: 'layout-grid' },
      { id: 'presensi', label: 'Presensi', ikon: 'user-check' },
      { id: 'siswa', label: 'Biodata Siswa', ikon: 'id-card' },
      { id: 'inventaris', label: 'Inventaris', ikon: 'archive' },
      { id: 'kalender', label: 'Kalender & AME', ikon: 'calendar' }
    ];
    if (peran === R.ADMIN_OPERATOR) {
      base.push({ id: 'pengaturan', label: 'Pengaturan', ikon: 'settings' });
    }
    return base;
  }

  /* ============================================================================
   * KALKULATOR ANALISIS MINGGU EFEKTIF (AME) & HARI BELAJAR EFEKTIF (HBE)
   * ========================================================================== */
  function parseTanggal(str) {
    var m = String(str || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return null;
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  }

  function formatTanggalISO(d) {
    var y = d.getFullYear();
    var m = String(d.getMonth() + 1);
    var day = String(d.getDate());
    return y + '-' + (m.length < 2 ? '0' + m : m) + '-' + (day.length < 2 ? '0' + day : day);
  }

  function tahunSemesterDariTA(tahunAjaran, semester) {
    var m = String(tahunAjaran || '2026/2027').match(/(\d{4})\D+(\d{4})/);
    var y1 = m ? Number(m[1]) : 2026;
    var y2 = m ? Number(m[2]) : (y1 + 1);
    return semester === 'Genap' ? y2 : y1;
  }

  function bulanDalamSemester(semester) {
    return semester === 'Genap' ? [1, 2, 3, 4, 5, 6] : [7, 8, 9, 10, 11, 12];
  }

  function hitungJumlahMingguBulan(year, month) {
    var daysInMonth = new Date(year, month, 0).getDate();
    var seninCount = 0;
    for (var d = 1; d <= daysInMonth; d++) {
      if (new Date(year, month - 1, d).getDay() === 1) seninCount++;
    }
    return Math.max(4, Math.min(5, seninCount));
  }

  CC.hitungAME = function (agendaList, tahunAjaran, semester, polaHari) {
    var pola = Number(polaHari) === 6 ? 6 : 5;
    var year = tahunSemesterDariTA(tahunAjaran, semester);
    var months = bulanDalamSemester(semester);

    var nonEfektifMap = {};
    var agendaByMonth = {};
    months.forEach(function (m) { agendaByMonth[m] = []; });

    agendaList.forEach(function (ag) {
      if (ag.tahun_ajaran && ag.tahun_ajaran !== tahunAjaran) return;
      if (ag.semester && ag.semester !== semester) return;
      var ds = parseTanggal(ag.tanggal_mulai);
      var de = parseTanggal(ag.tanggal_selesai || ag.tanggal_mulai);
      if (!ds) return;
      if (!de || de < ds) de = ds;

      var cur = new Date(ds.getTime());
      var touchedMonths = {};
      var isNonEfektifDay = (ag.kategori === 'Libur Nasional' || ag.kategori === 'Libur Sekolah' || boolVal(ag.kurangi_minggu_efektif));
      while (cur <= de) {
        var mm = cur.getMonth() + 1;
        if (agendaByMonth[mm]) {
          touchedMonths[mm] = true;
          if (isNonEfektifDay) nonEfektifMap[formatTanggalISO(cur)] = ag.nama_agenda;
        }
        cur.setDate(cur.getDate() + 1);
      }
      Object.keys(touchedMonths).forEach(function (mKey) {
        agendaByMonth[Number(mKey)].push(ag);
      });
    });

    var rows = [];
    var totMinggu = 0, totTidakEfektif = 0, totEfektif = 0, totHbe = 0;

    months.forEach(function (m) {
      var jmlMinggu = hitungJumlahMingguBulan(year, m);
      var listBulan = agendaByMonth[m] || [];
      var mTidakEfektif = 0;
      var ketList = [];

      listBulan.forEach(function (ag) {
        var bobot = boolVal(ag.kurangi_minggu_efektif) ? numFloat(ag.jumlah_minggu_tidak_efektif, 0) : 0;
        var ds = parseTanggal(ag.tanggal_mulai);
        if (bobot > 0 && ds && (ds.getMonth() + 1) === m) mTidakEfektif += bobot;
        if (ag.nama_agenda && ketList.indexOf(ag.nama_agenda) === -1) ketList.push(ag.nama_agenda);
      });

      if (mTidakEfektif > jmlMinggu) mTidakEfektif = jmlMinggu;
      var mEfektif = Math.max(0, Number((jmlMinggu - mTidakEfektif).toFixed(1)));

      var daysInMonth = new Date(year, m, 0).getDate();
      var hbe = 0;
      for (var d = 1; d <= daysInMonth; d++) {
        var dt = new Date(year, m - 1, d);
        var dow = dt.getDay();
        if (dow === 0 || (pola === 5 && dow === 6)) continue;
        if (nonEfektifMap[formatTanggalISO(dt)]) continue;
        hbe++;
      }

      totMinggu += jmlMinggu;
      totTidakEfektif += mTidakEfektif;
      totEfektif += mEfektif;
      totHbe += hbe;

      rows.push({
        bulan: m,
        nama_bulan: NAMA_BULAN[m],
        tahun: year,
        jumlah_minggu: jmlMinggu,
        minggu_tidak_efektif: Number(mTidakEfektif.toFixed(1)),
        minggu_efektif: mEfektif,
        hari_efektif: hbe,
        keterangan: ketList.join('; ') || 'Kegiatan belajar efektif penuh'
      });
    });

    return {
      tahun_ajaran: tahunAjaran,
      semester: semester,
      tahun_kalender: year,
      pola_hari_sekolah: pola,
      ringkasan: {
        total_minggu: totMinggu,
        minggu_tidak_efektif: Number(totTidakEfektif.toFixed(1)),
        minggu_efektif: Number(totEfektif.toFixed(1)),
        hari_efektif: totHbe
      },
      rincian: rows
    };
  };

  /* ============================================================================
   * HANDLER UTAMA & RBAC GUARD
   * ========================================================================== */
  CC.handle = function (req) {
    var action = String((req && req.action) || '');
    var a = CC.A[action];
    if (!a) return { ok: false, error: { code: 'NOT_FOUND', message: 'Aksi "' + action + '" tidak dikenal.' } };
    var ctx = { user: null, sesiOut: {} };
    if (!a.publik) {
      var u = CC.env.verifySession(req.token, ctx.sesiOut);
      if (!u) return { ok: false, error: { code: 'AUTH_REQUIRED', message: 'Sesi login tidak valid atau telah berakhir.' } };
      if (a.roles && a.roles.indexOf(u.peran) === -1) {
        return { ok: false, error: { code: 'FORBIDDEN', message: 'Peran Anda (' + u.peran + ') tidak memiliki izin untuk aksi ini.' } };
      }
      ctx.user = u;
    }

    try {
      var fn = function () { return a.fn(ctx, req.payload || {}); };
      var data = a.tulis ? CC.env.lock(fn) : fn();
      var res = { ok: true, data: data };
      if (ctx.sesiOut && ctx.sesiOut.tokenBaru) res.tokenBaru = ctx.sesiOut.tokenBaru;
      return res;
    } catch (e) {
      return {
        ok: false,
        error: {
          code: e.code || 'SERVER',
          message: e.message || 'Terjadi kesalahan saat memproses permintaan.',
          fields: e.fields || null
        }
      };
    }
  };

  function daftarAksi(nama, spec) { CC.A[nama] = spec; }

  /* ============================================================================
   * 1. AUTENTIKASI, BOOT & MANAJEMEN PENGGUNA (Lapis 1: ADMIN_OPERATOR)
   * ========================================================================== */
  daftarAksi('auth.login', {
    publik: true,
    tulis: false,
    fn: function (ctx, p) {
      var uname = trimStr(p.username).toLowerCase();
      var pass = String(p.password || '');
      if (!uname || !pass) {
        throw err('VALIDATION', 'Username/email dan sandi wajib diisi.', {
          username: !uname ? 'Wajib diisi' : '',
          password: !pass ? 'Wajib diisi' : ''
        });
      }

      // 1) Akses darurat = ADMIN_OPERATOR (Lapis 1 Utama)
      var emUser = String(CC.env.prop('EMERGENCY_USER', '') || '').toLowerCase();
      var emHash = CC.env.prop('EMERGENCY_PASS_HASH', '');
      var emSalt = CC.env.prop('EMERGENCY_SALT', '');
      if (emUser && uname === emUser && emHash && emSalt) {
        var lockUntil = Number(CC.env.prop('DARURAT_KUNCI_SAMPAI', '0') || 0);
        if (lockUntil > Date.now()) {
          var sisaMnt = Math.ceil((lockUntil - Date.now()) / 60000);
          throw err('LOCKED', 'Akses darurat dikunci sementara. Coba lagi dalam ' + sisaMnt + ' menit.');
        }
        var cocok = CC.env.samaAman(CC.env.hashPass(pass, emSalt), emHash);
        if (!cocok) {
          var gagal = Number(CC.env.prop('DARURAT_GAGAL', '0') || 0) + 1;
          CC.env.setProp('DARURAT_GAGAL', String(gagal));
          if (gagal >= 5) {
            CC.env.setProp('DARURAT_KUNCI_SAMPAI', String(Date.now() + 15 * 60000));
            CC.env.setProp('DARURAT_GAGAL', '0');
          }
          throw err('AUTH_FAILED', 'Username atau kata sandi salah.');
        }
        CC.env.setProp('DARURAT_GAGAL', '0');
        CC.env.delProp('DARURAT_KUNCI_SAMPAI');
        var adminDarurat = {
          id: 'USR-DARURAT',
          username: emUser,
          peran: R.ADMIN_OPERATOR,
          nama: 'Admin / Operator Sekolah',
          mapel: 'Administrator Utama',
          id_kelas: '',
          id_guru: '',
          darurat: true
        };
        return { token: CC.env.signSession(adminDarurat), me: adminDarurat };
      }

      // 2) Tabel Pengguna (Admin Operator / Guru Kelas / Guru Mapel)
      var users = safeAll(T.PENGGUNA);
      var found = null;
      for (var i = 0; i < users.length; i++) {
        if (trimStr(users[i].username_email).toLowerCase() === uname) {
          found = users[i];
          break;
        }
      }
      if (!found) throw err('AUTH_FAILED', 'Akun tidak ditemukan atau sandi salah.');
      if (!boolVal(found.status_aktif)) throw err('FORBIDDEN', 'Akun Anda sedang dinonaktifkan oleh Admin Operator.');

      var okPass = CC.env.samaAman(CC.env.hashPass(pass, found.salt_sandi || ''), found.hash_sandi || '');
      if (!okPass) throw err('AUTH_FAILED', 'Akun tidak ditemukan atau sandi salah.');

      var peranVal = (found.peran === R.ADMIN_OPERATOR || found.peran === R.GURU_KELAS || found.peran === R.GURU_MAPEL)
        ? found.peran : R.GURU_MAPEL;

      var me = {
        id: found.id_pengguna,
        id_guru: found.id_guru || '',
        username: found.username_email,
        peran: peranVal,
        nama: found.nama_lengkap,
        mapel: found.mata_pelajaran || (peranVal === R.ADMIN_OPERATOR ? 'Operator Sekolah' : (peranVal === R.GURU_KELAS ? 'Wali Kelas' : 'Guru Mapel')),
        id_kelas: found.id_kelas || '',
        darurat: false
      };
      return { token: CC.env.signSession(me), me: me };
    }
  });

  daftarAksi('auth.boot', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx) {
      var set = ambilPetaPengaturan();
      var masterGuru = safeAll(T.MASTER_GURU)
        .filter(function (g) { return boolVal(g.status_aktif); })
        .sort(function (a, b) { return String(a.nama_lengkap).localeCompare(String(b.nama_lengkap)); });
      var masterKelas = safeAll(T.MASTER_KELAS)
        .filter(function (k) { return boolVal(k.status_aktif); })
        .sort(function (a, b) { return String(a.nama_kelas).localeCompare(String(b.nama_kelas)); });

      var idKelasDefault = resolveKelasAktif(ctx, {}, set);
      var siswaAktif = safeAll(T.SISWA).filter(function (s) {
        return s.status_siswa === 'Aktif' && cocokKelas(s.id_kelas, idKelasDefault, set.id_kelas_aktif);
      });
      var inv = safeAll(T.INVENTARIS).filter(function (b) {
        return cocokKelas(b.id_kelas, idKelasDefault, set.id_kelas_aktif);
      });
      var rusak = 0;
      inv.forEach(function (b) { rusak += numInt(b.jumlah_rusak_ringan) + numInt(b.jumlah_rusak_berat); });

      return {
        me: ctx.user,
        menu: menuUntukPeran(ctx.user.peran),
        pengaturan: set,
        master_guru: masterGuru,
        master_kelas: masterKelas,
        id_kelas_default: idKelasDefault,
        hariIni: CC.env.today(),
        badge: {
          siswaAktif: siswaAktif.length,
          inventarisRusak: rusak
        }
      };
    }
  });

  daftarAksi('auth.gantiSandi', {
    roles: ALL_R,
    tulis: true,
    fn: function (ctx, p) {
      var lama = String(p.sandi_lama || '');
      var baru = String(p.sandi_baru || '');
      if (baru.length < 6) throw err('VALIDATION', 'Kata sandi baru minimal 6 karakter.');

      if (ctx.user.darurat) {
        var saltOld = CC.env.prop('EMERGENCY_SALT', '');
        var hashOld = CC.env.prop('EMERGENCY_PASS_HASH', '');
        if (!CC.env.samaAman(CC.env.hashPass(lama, saltOld), hashOld)) throw err('AUTH_FAILED', 'Kata sandi lama tidak sesuai.');
        var saltNew = CC.env.uuid();
        CC.env.setProp('EMERGENCY_SALT', saltNew);
        CC.env.setProp('EMERGENCY_PASS_HASH', CC.env.hashPass(baru, saltNew));
        catatAudit(ctx, 'auth.gantiSandi', 'Mengganti kata sandi akses darurat');
        return { message: 'Kata sandi darurat berhasil diperbarui.' };
      }

      var row = db().get(T.PENGGUNA, ctx.user.id);
      if (!row) throw err('NOT_FOUND', 'Akun pengguna tidak ditemukan.');
      if (!CC.env.samaAman(CC.env.hashPass(lama, row.salt_sandi || ''), row.hash_sandi || '')) throw err('AUTH_FAILED', 'Kata sandi lama tidak sesuai.');
      var sBaru = CC.env.uuid();
      db().update(T.PENGGUNA, row.id_pengguna, { salt_sandi: sBaru, hash_sandi: CC.env.hashPass(baru, sBaru) });
      catatAudit(ctx, 'auth.gantiSandi', 'Mengganti sandi sendiri');
      return { message: 'Kata sandi berhasil diperbarui.' };
    }
  });

  daftarAksi('user.list', {
    roles: [R.ADMIN_OPERATOR],
    tulis: false,
    fn: function () {
      return safeAll(T.PENGGUNA).map(function (u) {
        return {
          id_pengguna: u.id_pengguna,
          id_guru: u.id_guru || '',
          nama_lengkap: u.nama_lengkap,
          username_email: u.username_email,
          peran: u.peran,
          mata_pelajaran: u.mata_pelajaran,
          id_kelas: u.id_kelas || '',
          status_aktif: boolVal(u.status_aktif),
          dibuat_pada: u.dibuat_pada
        };
      });
    }
  });

  daftarAksi('user.save', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_pengguna);
      var idGuru = trimStr(p.id_guru);
      var nama = trimStr(p.nama_lengkap);
      var uname = trimStr(p.username_email).toLowerCase();
      var peran = (p.peran === R.ADMIN_OPERATOR || p.peran === R.GURU_KELAS || p.peran === R.GURU_MAPEL) ? p.peran : R.GURU_MAPEL;
      var mapel = trimStr(p.mata_pelajaran);
      var idKelas = trimStr(p.id_kelas);
      var sandi = String(p.sandi || '');

      // Jika dipilih dari Master Guru (combo box), lengkapi otomatis bila kosong
      if (idGuru) {
        var g = db().get(T.MASTER_GURU, idGuru);
        if (g) {
          if (!nama) nama = g.nama_lengkap;
          if (!mapel) mapel = g.mata_pelajaran || g.jabatan;
        }
      }
      if (!mapel) mapel = peran === R.ADMIN_OPERATOR ? 'Admin / Operator' : (peran === R.GURU_KELAS ? 'Wali Kelas' : 'Umum');
      if (!nama || !uname) throw err('VALIDATION', 'Nama lengkap dan username/email wajib diisi.');

      var semua = safeAll(T.PENGGUNA);
      var duplikat = semua.some(function (u) {
        return trimStr(u.username_email).toLowerCase() === uname && u.id_pengguna !== id;
      });
      if (duplikat) throw err('DUPLICATE', 'Username/email "' + uname + '" sudah digunakan.');

      if (id && db().get(T.PENGGUNA, id)) {
        var patch = {
          id_guru: idGuru,
          nama_lengkap: nama,
          username_email: uname,
          peran: peran,
          mata_pelajaran: mapel,
          id_kelas: idKelas,
          status_aktif: p.status_aktif === undefined ? 'TRUE' : (boolVal(p.status_aktif) ? 'TRUE' : 'FALSE')
        };
        if (sandi) {
          if (sandi.length < 6) throw err('VALIDATION', 'Kata sandi minimal 6 karakter.');
          var saltU = CC.env.uuid();
          patch.salt_sandi = saltU;
          patch.hash_sandi = CC.env.hashPass(sandi, saltU);
        }
        db().update(T.PENGGUNA, id, patch);
        catatAudit(ctx, 'user.save', 'Memperbarui akun ' + uname + ' (' + peran + ')');
        return { id_pengguna: id, message: 'Data akun pengguna berhasil diperbarui.' };
      } else {
        if (sandi.length < 6) throw err('VALIDATION', 'Kata sandi akun baru minimal 6 karakter.');
        var newId = 'USR-' + CC.env.uuid().slice(0, 6).toUpperCase();
        var saltNew = CC.env.uuid();
        db().insert(T.PENGGUNA, [{
          id_pengguna: newId,
          id_guru: idGuru,
          nama_lengkap: nama,
          username_email: uname,
          peran: peran,
          mata_pelajaran: mapel,
          id_kelas: idKelas,
          hash_sandi: CC.env.hashPass(sandi, saltNew),
          salt_sandi: saltNew,
          status_aktif: 'TRUE',
          dibuat_pada: CC.env.now()
        }]);
        catatAudit(ctx, 'user.save', 'Menambahkan akun ' + uname + ' (' + peran + ')');
        return { id_pengguna: newId, message: 'Akun pengguna berhasil ditambahkan.' };
      }
    }
  });

  daftarAksi('user.toggle', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_pengguna);
      var row = db().get(T.PENGGUNA, id);
      if (!row) throw err('NOT_FOUND', 'Akun pengguna tidak ditemukan.');
      var aktif = !boolVal(row.status_aktif);
      db().update(T.PENGGUNA, id, { status_aktif: aktif ? 'TRUE' : 'FALSE' });
      if (!aktif && CC.env.revokeUser) CC.env.revokeUser(row.username_email);
      catatAudit(ctx, 'user.toggle', (aktif ? 'Mengaktifkan ' : 'Menonaktifkan ') + row.username_email);
      return { id_pengguna: id, status_aktif: aktif };
    }
  });

  daftarAksi('user.resetPass', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_pengguna);
      var row = db().get(T.PENGGUNA, id);
      if (!row) throw err('NOT_FOUND', 'Akun pengguna tidak ditemukan.');
      var baru = trimStr(p.sandi_baru) || CC.env.sandiAcak(8);
      if (baru.length < 6) throw err('VALIDATION', 'Kata sandi baru minimal 6 karakter.');
      var salt = CC.env.uuid();
      db().update(T.PENGGUNA, id, { salt_sandi: salt, hash_sandi: CC.env.hashPass(baru, salt) });
      if (CC.env.revokeUser) CC.env.revokeUser(row.username_email);
      catatAudit(ctx, 'user.resetPass', 'Mereset sandi ' + row.username_email);
      return { id_pengguna: id, sandi_baru: baru, message: 'Kata sandi berhasil direset.' };
    }
  });

  /* ============================================================================
   * 1B. DATABASE MASTER GURU (Combo Box Sumber Guru)
   * ========================================================================== */
  daftarAksi('guru.list', {
    roles: ALL_R,
    tulis: false,
    fn: function () {
      return safeAll(T.MASTER_GURU).sort(function (a, b) {
        return String(a.nama_lengkap).localeCompare(String(b.nama_lengkap));
      });
    }
  });

  daftarAksi('guru.save', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_guru);
      var nama = trimStr(p.nama_lengkap);
      if (!nama) throw err('VALIDATION', 'Nama lengkap guru wajib diisi.');
      var data = {
        nip: trimStr(p.nip),
        nama_lengkap: nama,
        jabatan: trimStr(p.jabatan) || 'Guru Kelas',
        mata_pelajaran: trimStr(p.mata_pelajaran) || 'Guru Kelas',
        no_hp: normalisasiHp(p.no_hp),
        status_aktif: p.status_aktif === undefined ? 'TRUE' : (boolVal(p.status_aktif) ? 'TRUE' : 'FALSE'),
        diperbarui_pada: CC.env.now()
      };

      if (id && db().get(T.MASTER_GURU, id)) {
        db().update(T.MASTER_GURU, id, data);
        catatAudit(ctx, 'guru.save', 'Memperbarui master guru ' + nama);
        return { id_guru: id, message: 'Data guru berhasil diperbarui.' };
      } else {
        var newId = 'GRU-' + CC.env.uuid().slice(0, 6).toUpperCase();
        data.id_guru = newId;
        db().insert(T.MASTER_GURU, [data]);
        catatAudit(ctx, 'guru.save', 'Menambahkan master guru ' + nama);
        return { id_guru: newId, message: 'Guru baru berhasil ditambahkan ke Database Guru.' };
      }
    }
  });

  daftarAksi('guru.delete', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_guru);
      var row = db().get(T.MASTER_GURU, id);
      if (!row) throw err('NOT_FOUND', 'Data guru tidak ditemukan.');
      db().remove(T.MASTER_GURU, id);
      catatAudit(ctx, 'guru.delete', 'Menghapus guru ' + row.nama_lengkap);
      return { id_guru: id, message: 'Data guru dihapus dari Database Guru.' };
    }
  });

  /* ============================================================================
   * 1C. DATABASE MASTER KELAS (Combo Box Sumber Kelas)
   * ========================================================================== */
  daftarAksi('kelas.list', {
    roles: ALL_R,
    tulis: false,
    fn: function () {
      return safeAll(T.MASTER_KELAS).sort(function (a, b) {
        return String(a.nama_kelas).localeCompare(String(b.nama_kelas));
      });
    }
  });

  daftarAksi('kelas.save', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var id = trimStr(p.id_kelas);
      var namaKelas = trimStr(p.nama_kelas);
      if (!namaKelas) throw err('VALIDATION', 'Nama kelas wajib diisi.');

      var idGuruWali = trimStr(p.id_guru_wali);
      var namaWali = trimStr(p.nama_wali_kelas);
      var nipWali = trimStr(p.nip_wali_kelas);
      if (idGuruWali) {
        var g = db().get(T.MASTER_GURU, idGuruWali);
        if (g) {
          namaWali = g.nama_lengkap;
          nipWali = g.nip || '';
        }
      }

      var data = {
        nama_kelas: namaKelas,
        tingkat: trimStr(p.tingkat) || '',
        id_guru_wali: idGuruWali,
        nama_wali_kelas: namaWali,
        nip_wali_kelas: nipWali,
        tahun_ajaran: trimStr(p.tahun_ajaran) || set.tahun_ajaran,
        ruang: trimStr(p.ruang) || namaKelas,
        status_aktif: p.status_aktif === undefined ? 'TRUE' : (boolVal(p.status_aktif) ? 'TRUE' : 'FALSE'),
        diperbarui_pada: CC.env.now()
      };

      if (id && db().get(T.MASTER_KELAS, id)) {
        db().update(T.MASTER_KELAS, id, data);
        catatAudit(ctx, 'kelas.save', 'Memperbarui master kelas ' + namaKelas);
        return { id_kelas: id, message: 'Data kelas berhasil diperbarui.' };
      } else {
        var newId = 'KLS-' + namaKelas.replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 6) + '-' + CC.env.uuid().slice(0, 4).toUpperCase();
        data.id_kelas = newId;
        db().insert(T.MASTER_KELAS, [data]);
        catatAudit(ctx, 'kelas.save', 'Menambahkan master kelas ' + namaKelas);
        return { id_kelas: newId, message: 'Kelas baru berhasil ditambahkan ke Database Kelas.' };
      }
    }
  });

  daftarAksi('kelas.delete', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_kelas);
      var row = db().get(T.MASTER_KELAS, id);
      if (!row) throw err('NOT_FOUND', 'Data kelas tidak ditemukan.');
      db().remove(T.MASTER_KELAS, id);
      catatAudit(ctx, 'kelas.delete', 'Menghapus kelas ' + row.nama_kelas);
      return { id_kelas: id, message: 'Data kelas dihapus dari Database Kelas.' };
    }
  });

  /* ============================================================================
   * 2. DASHBOARD RINGKASAN KELAS
   * ========================================================================== */
  daftarAksi('dash.data', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var ta = p.tahun_ajaran || set.tahun_ajaran;
      var sem = p.semester || set.semester_aktif;
      var idKelas = resolveKelasAktif(ctx, p, set);
      var todayStr = CC.env.today();
      var todayDate = parseTanggal(todayStr) || new Date();
      var curMonth = todayDate.getMonth() + 1;
      var prevMonth = curMonth === 1 ? 12 : curMonth - 1;

      var allSiswa = safeAll(T.SISWA).filter(function (s) {
        return cocokKelas(s.id_kelas, idKelas, set.id_kelas_aktif);
      });
      var aktif = allSiswa.filter(function (s) { return s.status_siswa === 'Aktif'; });
      var jmlL = aktif.filter(function (s) { return s.jenis_kelamin === 'L'; }).length;
      var jmlP = aktif.filter(function (s) { return s.jenis_kelamin === 'P'; }).length;
      var siswaMap = {};
      aktif.forEach(function (s) { siswaMap[s.id_siswa] = s; });

      var presAll = safeAll(T.PRESENSI).filter(function (r) {
        return (!r.tahun_ajaran || r.tahun_ajaran === ta) &&
          (!r.semester || r.semester === sem) &&
          cocokKelas(r.id_kelas, idKelas, set.id_kelas_aktif);
      });

      var semCount = { H: 0, I: 0, S: 0, A: 0 };
      var blnCount = { H: 0, I: 0, S: 0, A: 0 };
      var prevCount = { H: 0, I: 0, S: 0, A: 0 };
      var hariIniCount = { H: 0, I: 0, S: 0, A: 0 };
      var perhatianMap = {};
      var mingguanIni = [0, 0, 0, 0], mingguanIniTot = [0, 0, 0, 0];
      var mingguanLalu = [0, 0, 0, 0], mingguanLaluTot = [0, 0, 0, 0];

      var bulanTerakhirData = curMonth;
      var adaBulanIni = presAll.some(function (r) { return Number(r.bulan) === curMonth; });
      if (!adaBulanIni && presAll.length) {
        var maxB = 0;
        presAll.forEach(function (r) { var b = Number(r.bulan); if (b > maxB) maxB = b; });
        if (maxB > 0) {
          bulanTerakhirData = maxB;
          prevMonth = maxB === 1 ? 12 : maxB - 1;
        }
      }

      presAll.forEach(function (r) {
        var st = String(r.status || 'H').toUpperCase();
        if (semCount[st] === undefined) return;
        semCount[st]++;
        var b = Number(r.bulan);
        var dObj = parseTanggal(r.tanggal);
        var weekIdx = dObj ? Math.min(3, Math.floor((dObj.getDate() - 1) / 7)) : 0;

        if (b === bulanTerakhirData) {
          blnCount[st]++;
          mingguanIniTot[weekIdx]++;
          if (st === 'H') mingguanIni[weekIdx]++;
          if (st !== 'H' && siswaMap[r.id_siswa]) {
            if (!perhatianMap[r.id_siswa]) {
              perhatianMap[r.id_siswa] = { id_siswa: r.id_siswa, nama: siswaMap[r.id_siswa].nama_lengkap, I: 0, S: 0, A: 0 };
            }
            perhatianMap[r.id_siswa][st]++;
          }
        } else if (b === prevMonth) {
          prevCount[st]++;
          mingguanLaluTot[weekIdx]++;
          if (st === 'H') mingguanLalu[weekIdx]++;
        }
        if (r.tanggal === todayStr) hariIniCount[st]++;
      });

      var totSem = semCount.H + semCount.I + semCount.S + semCount.A;
      var totBln = blnCount.H + blnCount.I + blnCount.S + blnCount.A;
      var totPrev = prevCount.H + prevCount.I + prevCount.S + prevCount.A;
      var pctBln = totBln ? Number(((blnCount.H / totBln) * 100).toFixed(1)) : 100;
      var pctPrev = totPrev ? Number(((prevCount.H / totPrev) * 100).toFixed(1)) : pctBln;
      var deltaBln = Number((pctBln - pctPrev).toFixed(1));

      var trenIni = mingguanIni.map(function (h, i) { return mingguanIniTot[i] ? Number(((h / mingguanIniTot[i]) * 100).toFixed(1)) : null; });
      var trenLalu = mingguanLalu.map(function (h, i) { return mingguanLaluTot[i] ? Number(((h / mingguanLaluTot[i]) * 100).toFixed(1)) : null; });

      var invAll = safeAll(T.INVENTARIS).filter(function (b) { return cocokKelas(b.id_kelas, idKelas, set.id_kelas_aktif); });
      var invBaik = 0, invRR = 0, invRB = 0;
      invAll.forEach(function (b) {
        invBaik += numInt(b.jumlah_baik);
        invRR += numInt(b.jumlah_rusak_ringan);
        invRB += numInt(b.jumlah_rusak_berat);
      });
      var invTotal = invBaik + invRR + invRB;
      var invPctBaik = invTotal ? Math.round((invBaik / invTotal) * 100) : 100;

      var kalAll = safeAll(T.KALENDER);
      var upcoming = kalAll.filter(function (a) {
        return (!a.tahun_ajaran || a.tahun_ajaran === ta) && String(a.tanggal_selesai || a.tanggal_mulai) >= todayStr;
      }).sort(function (a, b) { return String(a.tanggal_mulai).localeCompare(String(b.tanggal_mulai)); });
      if (!upcoming.length) {
        upcoming = kalAll.filter(function (a) { return !a.tahun_ajaran || a.tahun_ajaran === ta; })
          .sort(function (a, b) { return String(b.tanggal_mulai).localeCompare(String(a.tanggal_mulai)); });
      }
      var agendaTerdekat = upcoming.slice(0, 4).map(function (a) {
        var ds = parseTanggal(a.tanggal_mulai);
        var selisih = ds ? Math.round((ds.getTime() - todayDate.getTime()) / 86400000) : 0;
        return { id_agenda: a.id_agenda, nama_agenda: a.nama_agenda, kategori: a.kategori, tanggal_mulai: a.tanggal_mulai, tanggal_selesai: a.tanggal_selesai, selisih_hari: selisih };
      });

      var perhatianList = Object.keys(perhatianMap).map(function (k) { return perhatianMap[k]; })
        .sort(function (a, b) { return (b.A * 3 + b.S + b.I) - (a.A * 3 + a.S + a.I); });

      return {
        id_kelas: idKelas,
        tahun_ajaran: ta,
        semester: sem,
        bulan_aktif: bulanTerakhirData,
        nama_bulan_aktif: NAMA_BULAN[bulanTerakhirData],
        kpi: {
          total_siswa: aktif.length,
          laki_laki: jmlL,
          perempuan: jmlP,
          kehadiran_bulan_pct: pctBln,
          kehadiran_delta: deltaBln,
          hari_ini: hariIniCount,
          perhatian_jumlah: perhatianList.length,
          perhatian_rincian: { I: blnCount.I, S: blnCount.S, A: blnCount.A },
          perhatian_siswa: perhatianList.slice(0, 5),
          inventaris_baik_pct: invPctBaik,
          inventaris_baik: invBaik,
          inventaris_total: invTotal
        },
        rekap_semester: {
          total: totSem,
          H: semCount.H, I: semCount.I, S: semCount.S, A: semCount.A,
          pct: {
            H: totSem ? Number(((semCount.H / totSem) * 100).toFixed(1)) : 0,
            I: totSem ? Number(((semCount.I / totSem) * 100).toFixed(1)) : 0,
            S: totSem ? Number(((semCount.S / totSem) * 100).toFixed(1)) : 0,
            A: totSem ? Number(((semCount.A / totSem) * 100).toFixed(1)) : 0
          }
        },
        inventaris_distribusi: { total: invTotal, baik: invBaik, rusak_ringan: invRR, rusak_berat: invRB },
        tren_mingguan: { label: ['Minggu 1', 'Minggu 2', 'Minggu 3', 'Minggu 4'], bulan_ini: trenIni, bulan_lalu: trenLalu },
        agenda_terdekat: agendaTerdekat
      };
    }
  });

  /* ============================================================================
   * 3. MODUL A — DAFTAR HADIR SISWA (PRESENSI & REKAP)
   * ========================================================================== */
  daftarAksi('presensi.hari', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var tanggal = trimStr(p.tanggal) || CC.env.today();
      var ta = trimStr(p.tahun_ajaran) || set.tahun_ajaran;
      var sem = trimStr(p.semester) || set.semester_aktif;
      var idKelas = resolveKelasAktif(ctx, p, set);

      var siswaAktif = safeAll(T.SISWA)
        .filter(function (s) { return s.status_siswa === 'Aktif' && cocokKelas(s.id_kelas, idKelas, set.id_kelas_aktif); })
        .sort(function (a, b) { return String(a.nama_lengkap).localeCompare(String(b.nama_lengkap)); });

      var presMap = {};
      safeAll(T.PRESENSI).forEach(function (r) {
        if (r.tanggal === tanggal) presMap[r.id_siswa] = r;
      });

      var infoKalender = [];
      safeAll(T.KALENDER).forEach(function (ag) {
        var s = String(ag.tanggal_mulai || '');
        var e = String(ag.tanggal_selesai || ag.tanggal_mulai || '');
        if (s && tanggal >= s && tanggal <= e) {
          infoKalender.push({ nama_agenda: ag.nama_agenda, kategori: ag.kategori, keterangan: ag.keterangan });
        }
      });

      var today = CC.env.today();
      var terkunci = (ctx.user.peran === R.GURU_MAPEL && tanggal < today);

      var daftar = siswaAktif.map(function (s) {
        var pr = presMap[s.id_siswa];
        return {
          id_siswa: s.id_siswa, id_kelas: s.id_kelas || idKelas, nis: s.nis, nama_lengkap: s.nama_lengkap, jenis_kelamin: s.jenis_kelamin,
          status: pr ? pr.status : '', keterangan: pr ? pr.keterangan : '', url_lampiran: pr ? pr.url_lampiran : '',
          diinput_oleh: pr ? pr.diinput_oleh : '', waktu_simpan: pr ? pr.waktu_simpan : ''
        };
      });

      return {
        id_kelas: idKelas, tanggal: tanggal, tahun_ajaran: ta, semester: sem,
        terkunci: terkunci, sudah_terisi: Object.keys(presMap).length > 0, info_kalender: infoKalender, daftar: daftar
      };
    }
  });

  daftarAksi('presensi.simpan', {
    roles: ALL_R,
    tulis: true,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var tanggal = trimStr(p.tanggal);
      if (!parseTanggal(tanggal)) throw err('VALIDATION', 'Format tanggal presensi tidak valid (YYYY-MM-DD).');

      var today = CC.env.today();
      if (ctx.user.peran === R.GURU_MAPEL && tanggal < today) {
        throw err('FORBIDDEN', 'Guru Bidang Studi tidak dapat mengubah presensi tanggal lampau. Hubungi Wali Kelas / Operator.');
      }

      var items = Array.isArray(p.items) ? p.items : [];
      if (!items.length) throw err('VALIDATION', 'Daftar presensi kosong.');

      var idKelas = resolveKelasAktif(ctx, p, set);
      var ta = trimStr(p.tahun_ajaran) || set.tahun_ajaran;
      var sem = trimStr(p.semester) || set.semester_aktif;
      var bulan = Number(tanggal.slice(5, 7));
      var now = CC.env.now();
      var penginput = ctx.user.nama || ctx.user.username;

      var toInsert = [];
      var updated = 0;

      items.forEach(function (it) {
        var idSiswa = trimStr(it.id_siswa);
        var st = trimStr(it.status).toUpperCase();
        if (!idSiswa || ['H', 'I', 'S', 'A'].indexOf(st) === -1) return;

        var idPres = tanggal + '_' + idSiswa;
        var lampiran = trimStr(it.url_lampiran);
        if (it.lampiran_data_url && CC.env.saveFile) {
          lampiran = CC.env.saveFile(it.lampiran_data_url, 'FOLDER_LAMPIRAN', 'izin_' + idPres);
        }

        var existing = db().get(T.PRESENSI, idPres);
        if (existing) {
          db().update(T.PRESENSI, idPres, {
            id_kelas: idKelas, tahun_ajaran: ta, semester: sem, bulan: bulan, status: st,
            keterangan: trimStr(it.keterangan), url_lampiran: lampiran || existing.url_lampiran || '',
            diinput_oleh: penginput, waktu_simpan: now
          });
          updated++;
        } else {
          toInsert.push({
            id_presensi: idPres, id_kelas: idKelas, tanggal: tanggal, tahun_ajaran: ta, semester: sem, bulan: bulan,
            id_siswa: idSiswa, status: st, keterangan: trimStr(it.keterangan), url_lampiran: lampiran,
            diinput_oleh: penginput, waktu_simpan: now
          });
        }
      });

      if (toInsert.length) db().insert(T.PRESENSI, toInsert);
      catatAudit(ctx, 'presensi.simpan', 'Kelas ' + idKelas + ' tgl ' + tanggal + ' (' + (toInsert.length + updated) + ' siswa)');
      return {
        tanggal: tanggal, tersimpan: toInsert.length + updated, baru: toInsert.length, diperbarui: updated,
        message: 'Presensi tanggal ' + tanggal + ' berhasil disimpan (' + (toInsert.length + updated) + ' siswa).'
      };
    }
  });

  daftarAksi('presensi.rekap', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var ta = trimStr(p.tahun_ajaran) || set.tahun_ajaran;
      var sem = trimStr(p.semester) || set.semester_aktif;
      var idKelas = resolveKelasAktif(ctx, p, set);
      var bulan = Number(p.bulan) || (sem === 'Genap' ? 1 : 10);
      var mode = p.mode === 'semester' ? 'semester' : 'bulanan';

      var siswaList = safeAll(T.SISWA)
        .filter(function (s) { return s.status_siswa === 'Aktif' && cocokKelas(s.id_kelas, idKelas, set.id_kelas_aktif); })
        .sort(function (a, b) { return String(a.nama_lengkap).localeCompare(String(b.nama_lengkap)); });

      var pres = safeAll(T.PRESENSI).filter(function (r) {
        if (r.tahun_ajaran && r.tahun_ajaran !== ta) return false;
        if (r.semester && r.semester !== sem) return false;
        if (!cocokKelas(r.id_kelas, idKelas, set.id_kelas_aktif)) return false;
        if (mode === 'bulanan' && Number(r.bulan) !== bulan) return false;
        return true;
      });

      var bySiswa = {};
      var tanggalSet = {};
      pres.forEach(function (r) {
        if (!bySiswa[r.id_siswa]) bySiswa[r.id_siswa] = { H: 0, I: 0, S: 0, A: 0, hari: {} };
        var st = String(r.status || '').toUpperCase();
        if (bySiswa[r.id_siswa][st] !== undefined) bySiswa[r.id_siswa][st]++;
        var dayNum = Number(String(r.tanggal || '').slice(8, 10));
        if (dayNum > 0) bySiswa[r.id_siswa].hari[dayNum] = st;
        if (r.tanggal) tanggalSet[r.tanggal] = 1;
      });

      var year = tahunSemesterDariTA(ta, sem);
      var jmlHariBulan = mode === 'bulanan' ? new Date(year, bulan, 0).getDate() : 0;

      var baris = siswaList.map(function (s) {
        var rec = bySiswa[s.id_siswa] || { H: 0, I: 0, S: 0, A: 0, hari: {} };
        var tot = rec.H + rec.I + rec.S + rec.A;
        var pct = tot ? Number(((rec.H / tot) * 100).toFixed(1)) : 0;
        return {
          id_siswa: s.id_siswa, nis: s.nis, nisn: s.nisn, nama_lengkap: s.nama_lengkap, jenis_kelamin: s.jenis_kelamin,
          H: rec.H, I: rec.I, S: rec.S, A: rec.A, total: tot, persen_hadir: pct,
          peringatan: tot > 0 && pct < 85, hari: mode === 'bulanan' ? rec.hari : undefined
        };
      });

      var totAll = { H: 0, I: 0, S: 0, A: 0 };
      baris.forEach(function (b) { totAll.H += b.H; totAll.I += b.I; totAll.S += b.S; totAll.A += b.A; });
      var sumTot = totAll.H + totAll.I + totAll.S + totAll.A;

      return {
        id_kelas: idKelas, mode: mode, tahun_ajaran: ta, semester: sem, bulan: bulan,
        nama_bulan: NAMA_BULAN[bulan] || '', tahun: year, jumlah_hari_bulan: jmlHariBulan,
        hari_tercatat: Object.keys(tanggalSet).length,
        ringkasan: { H: totAll.H, I: totAll.I, S: totAll.S, A: totAll.A, persen_hadir: sumTot ? Number(((totAll.H / sumTot) * 100).toFixed(1)) : 0 },
        baris: baris
      };
    }
  });

  /* ============================================================================
   * 4. MODUL B — BUKU INDUK / BIODATA SISWA
   * ========================================================================== */
  daftarAksi('siswa.list', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var idKelas = resolveKelasAktif(ctx, p, set);
      return safeAll(T.SISWA)
        .filter(function (s) { return cocokKelas(s.id_kelas, idKelas, set.id_kelas_aktif); })
        .sort(function (a, b) { return String(a.nama_lengkap).localeCompare(String(b.nama_lengkap)); });
    }
  });

  daftarAksi('siswa.save', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var id = trimStr(p.id_siswa);
      var idKelas = trimStr(p.id_kelas) || resolveKelasAktif(ctx, p, set);
      var nis = trimStr(p.nis);
      var nisn = trimStr(p.nisn);
      var nama = trimStr(p.nama_lengkap);
      var jk = p.jenis_kelamin === 'P' ? 'P' : 'L';
      var errors = {};

      if (!nis) errors.nis = 'NIS wajib diisi.';
      if (!nama) errors.nama_lengkap = 'Nama lengkap wajib diisi.';
      if (nisn && !/^\d{10}$/.test(nisn)) errors.nisn = 'NISN harus tepat 10 digit angka.';
      if (Object.keys(errors).length) throw err('VALIDATION', 'Periksa kembali isian biodata siswa.', errors);

      var semua = safeAll(T.SISWA);
      var dup = semua.some(function (s) { return trimStr(s.nis) === nis && s.id_siswa !== id; });
      if (dup) throw err('DUPLICATE', 'NIS "' + nis + '" sudah terdaftar pada siswa lain.', { nis: 'NIS sudah digunakan.' });

      var urlFoto = trimStr(p.url_foto);
      if (p.foto_data_url && CC.env.saveFile) {
        urlFoto = CC.env.saveFile(p.foto_data_url, 'FOLDER_FOTO_SISWA', 'siswa_' + nis);
      }

      var data = {
        id_kelas: idKelas, nis: nis, nisn: nisn, nama_lengkap: nama, jenis_kelamin: jk,
        tempat_lahir: trimStr(p.tempat_lahir), tanggal_lahir: trimStr(p.tanggal_lahir),
        agama: trimStr(p.agama) || 'Islam', alamat_siswa: trimStr(p.alamat_siswa),
        nama_ayah: trimStr(p.nama_ayah), pekerjaan_ayah: trimStr(p.pekerjaan_ayah),
        nama_ibu: trimStr(p.nama_ibu), pekerjaan_ibu: trimStr(p.pekerjaan_ibu),
        nama_wali: trimStr(p.nama_wali), pekerjaan_wali: trimStr(p.pekerjaan_wali),
        alamat_ortu_wali: trimStr(p.alamat_ortu_wali), no_hp_wali: normalisasiHp(p.no_hp_wali),
        status_siswa: trimStr(p.status_siswa) || 'Aktif', url_foto: urlFoto, diperbarui_pada: CC.env.now()
      };

      if (id && db().get(T.SISWA, id)) {
        if (!data.url_foto) data.url_foto = db().get(T.SISWA, id).url_foto || '';
        db().update(T.SISWA, id, data);
        catatAudit(ctx, 'siswa.save', 'Memperbarui biodata ' + nama + ' (' + nis + ')');
        return { id_siswa: id, message: 'Biodata siswa berhasil diperbarui.' };
      } else {
        var newId = 'SIS-' + CC.env.uuid().slice(0, 8).toUpperCase();
        data.id_siswa = newId;
        db().insert(T.SISWA, [data]);
        catatAudit(ctx, 'siswa.save', 'Menambahkan siswa baru ' + nama + ' (' + nis + ')');
        return { id_siswa: newId, message: 'Siswa baru berhasil ditambahkan ke Buku Induk.' };
      }
    }
  });

  daftarAksi('siswa.delete', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_siswa);
      var row = db().get(T.SISWA, id);
      if (!row) throw err('NOT_FOUND', 'Data siswa tidak ditemukan.');
      db().remove(T.SISWA, id);
      catatAudit(ctx, 'siswa.delete', 'Menghapus siswa ' + row.nama_lengkap + ' (' + row.nis + ')');
      return { id_siswa: id, message: 'Data siswa berhasil dihapus.' };
    }
  });

  daftarAksi('siswa.importCsv', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var defaultKelas = trimStr(p.id_kelas) || resolveKelasAktif(ctx, p, set);
      var rows = Array.isArray(p.rows) ? p.rows : [];
      if (!rows.length) throw err('VALIDATION', 'Tidak ada baris siswa untuk diimpor.');

      // Peta nama kelas -> id_kelas agar kolom Kelas dari Excel otomatis cocok
      var kelasByName = {};
      safeAll(T.MASTER_KELAS).forEach(function (k) {
        kelasByName[trimStr(k.nama_kelas).toLowerCase()] = k.id_kelas;
        kelasByName[trimStr(k.id_kelas).toLowerCase()] = k.id_kelas;
      });

      var existingByNis = {};
      safeAll(T.SISWA).forEach(function (s) { if (s.nis) existingByNis[trimStr(s.nis)] = s; });

      var inserted = 0, updated = 0, skipped = 0;
      var toInsert = [];
      var now = CC.env.now();

      rows.forEach(function (r) {
        var nis = trimStr(r.nis);
        var nama = trimStr(r.nama_lengkap);
        if (!nis || !nama) { skipped++; return; }

        var rawK = trimStr(r.id_kelas || r.kelas).toLowerCase();
        var idK = (rawK && kelasByName[rawK]) ? kelasByName[rawK] : defaultKelas;

        var payload = {
          id_kelas: idK,
          nis: nis,
          nisn: trimStr(r.nisn),
          nama_lengkap: nama,
          jenis_kelamin: String(r.jenis_kelamin || 'L').toUpperCase().charAt(0) === 'P' ? 'P' : 'L',
          tempat_lahir: trimStr(r.tempat_lahir),
          tanggal_lahir: trimStr(r.tanggal_lahir),
          agama: trimStr(r.agama) || 'Islam',
          alamat_siswa: trimStr(r.alamat_siswa || r.alamat_ortu_wali),
          nama_ayah: trimStr(r.nama_ayah),
          pekerjaan_ayah: trimStr(r.pekerjaan_ayah),
          nama_ibu: trimStr(r.nama_ibu),
          pekerjaan_ibu: trimStr(r.pekerjaan_ibu),
          nama_wali: trimStr(r.nama_wali),
          pekerjaan_wali: trimStr(r.pekerjaan_wali),
          alamat_ortu_wali: trimStr(r.alamat_ortu_wali || r.alamat_siswa),
          no_hp_wali: normalisasiHp(r.no_hp_wali),
          status_siswa: trimStr(r.status_siswa) || 'Aktif',
          url_foto: trimStr(r.url_foto),
          diperbarui_pada: now
        };

        if (existingByNis[nis]) {
          db().update(T.SISWA, existingByNis[nis].id_siswa, payload);
          updated++;
        } else {
          payload.id_siswa = 'SIS-' + CC.env.uuid().slice(0, 8).toUpperCase();
          existingByNis[nis] = payload;
          toInsert.push(payload);
          inserted++;
        }
      });

      if (toInsert.length) db().insert(T.SISWA, toInsert);
      catatAudit(ctx, 'siswa.importCsv', 'Impor Excel/CSV: +' + inserted + ' baru, ' + updated + ' diperbarui');
      return {
        inserted: inserted, updated: updated, skipped: skipped,
        message: 'Impor Excel selesai: ' + inserted + ' baru, ' + updated + ' diperbarui, ' + skipped + ' dilewati.'
      };
    }
  });

  /* ============================================================================
   * 5. MODUL C — BUKU INVENTARIS KELAS
   * ========================================================================== */
  daftarAksi('inventaris.list', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var idKelas = resolveKelasAktif(ctx, p, set);
      return safeAll(T.INVENTARIS)
        .filter(function (b) { return cocokKelas(b.id_kelas, idKelas, set.id_kelas_aktif); })
        .sort(function (a, b) { return String(a.kode_barang).localeCompare(String(b.kode_barang)); });
    }
  });

  daftarAksi('inventaris.save', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var idKelas = trimStr(p.id_kelas) || resolveKelasAktif(ctx, p, set);
      var kodeLama = trimStr(p.kode_lama);
      var kode = trimStr(p.kode_barang);
      var nama = trimStr(p.nama_barang);
      if (!nama) throw err('VALIDATION', 'Nama barang wajib diisi.', { nama_barang: 'Wajib diisi.' });

      if (!kode) {
        var count = safeAll(T.INVENTARIS).length + 1;
        kode = 'INV-KLS-' + String(count).padStart(3, '0');
        while (db().get(T.INVENTARIS, kode)) { count++; kode = 'INV-KLS-' + String(count).padStart(3, '0'); }
      }

      var urlFoto = trimStr(p.url_foto);
      if (p.foto_data_url && CC.env.saveFile) {
        urlFoto = CC.env.saveFile(p.foto_data_url, 'FOLDER_FOTO_INVENTARIS', 'inv_' + kode);
      }

      var rowData = {
        kode_barang: kode, id_kelas: idKelas, nama_barang: nama, kategori: trimStr(p.kategori) || 'Mebel',
        jumlah_baik: numInt(p.jumlah_baik, 0), jumlah_rusak_ringan: numInt(p.jumlah_rusak_ringan, 0),
        jumlah_rusak_berat: numInt(p.jumlah_rusak_berat, 0), satuan: trimStr(p.satuan) || 'Unit',
        sumber_perolehan: trimStr(p.sumber_perolehan) || 'BOS', tahun_perolehan: numInt(p.tahun_perolehan, new Date().getFullYear()),
        keterangan: trimStr(p.keterangan), url_foto: urlFoto, tanggal_cek: trimStr(p.tanggal_cek) || CC.env.today(),
        diperbarui_oleh: ctx.user.nama || ctx.user.username
      };

      var targetId = kodeLama || kode;
      var exist = db().get(T.INVENTARIS, targetId);
      if (exist) {
        if (!rowData.url_foto) rowData.url_foto = exist.url_foto || '';
        db().update(T.INVENTARIS, targetId, rowData);
        catatAudit(ctx, 'inventaris.save', 'Memperbarui inventaris ' + kode + ' (' + nama + ')');
        return { kode_barang: kode, message: 'Data inventaris berhasil diperbarui.' };
      } else {
        db().insert(T.INVENTARIS, [rowData]);
        catatAudit(ctx, 'inventaris.save', 'Menambahkan inventaris ' + kode + ' (' + nama + ')');
        return { kode_barang: kode, message: 'Barang inventaris berhasil ditambahkan.' };
      }
    }
  });

  daftarAksi('inventaris.delete', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var kode = trimStr(p.kode_barang);
      var row = db().get(T.INVENTARIS, kode);
      if (!row) throw err('NOT_FOUND', 'Barang inventaris tidak ditemukan.');
      db().remove(T.INVENTARIS, kode);
      catatAudit(ctx, 'inventaris.delete', 'Menghapus barang ' + kode + ' (' + row.nama_barang + ')');
      return { kode_barang: kode, message: 'Barang inventaris berhasil dihapus.' };
    }
  });

  daftarAksi('inventaris.lapor', {
    roles: ALL_R,
    tulis: true,
    fn: function (ctx, p) {
      var kode = trimStr(p.kode_barang);
      var catatan = trimStr(p.catatan);
      var row = db().get(T.INVENTARIS, kode);
      if (!row) throw err('NOT_FOUND', 'Barang inventaris tidak ditemukan.');
      if (!catatan) throw err('VALIDATION', 'Catatan laporan kerusakan wajib diisi.');

      var pelapor = ctx.user.nama || ctx.user.username;
      var stamp = '[' + CC.env.today() + ' - ' + pelapor + ']: ' + catatan;
      var ketBaru = row.keterangan ? (row.keterangan + ' | ' + stamp) : stamp;
      db().update(T.INVENTARIS, kode, { keterangan: ketBaru, tanggal_cek: CC.env.today(), diperbarui_oleh: pelapor });
      catatAudit(ctx, 'inventaris.lapor', 'Laporan kondisi ' + kode + ': ' + catatan);
      return { kode_barang: kode, message: 'Laporan kondisi barang berhasil dicatat.' };
    }
  });

  /* ============================================================================
   * 6. MODUL D — KALENDER PENDIDIKAN & ANALISIS MINGGU EFEKTIF (AME)
   * ========================================================================== */
  daftarAksi('kalender.list', {
    roles: ALL_R,
    tulis: false,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var ta = trimStr(p.tahun_ajaran) || set.tahun_ajaran;
      var sem = trimStr(p.semester) || set.semester_aktif;
      var pola = p.pola_hari_sekolah ? Number(p.pola_hari_sekolah) : Number(set.pola_hari_sekolah || 5);

      var semua = safeAll(T.KALENDER)
        .filter(function (a) { return (!a.tahun_ajaran || a.tahun_ajaran === ta) && (!a.semester || a.semester === sem); })
        .sort(function (a, b) { return String(a.tanggal_mulai).localeCompare(String(b.tanggal_mulai)); });

      return { tahun_ajaran: ta, semester: sem, pola_hari_sekolah: pola, agenda: semua, ame: CC.hitungAME(semua, ta, sem, pola) };
    }
  });

  daftarAksi('kalender.save', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var set = ambilPetaPengaturan();
      var id = trimStr(p.id_agenda);
      var nama = trimStr(p.nama_agenda);
      var mulai = trimStr(p.tanggal_mulai);
      var selesai = trimStr(p.tanggal_selesai) || mulai;
      if (!nama || !parseTanggal(mulai)) throw err('VALIDATION', 'Nama agenda dan tanggal mulai wajib diisi.');
      if (!parseTanggal(selesai) || selesai < mulai) selesai = mulai;

      var payload = {
        tahun_ajaran: trimStr(p.tahun_ajaran) || set.tahun_ajaran,
        semester: trimStr(p.semester) || set.semester_aktif,
        tanggal_mulai: mulai, tanggal_selesai: selesai,
        kategori: trimStr(p.kategori) || 'Kegiatan Sekolah', nama_agenda: nama,
        kurangi_minggu_efektif: boolVal(p.kurangi_minggu_efektif) ? 'TRUE' : 'FALSE',
        jumlah_minggu_tidak_efektif: boolVal(p.kurangi_minggu_efektif) ? numFloat(p.jumlah_minggu_tidak_efektif, 1) : 0,
        keterangan: trimStr(p.keterangan)
      };

      if (id && db().get(T.KALENDER, id)) {
        db().update(T.KALENDER, id, payload);
        catatAudit(ctx, 'kalender.save', 'Memperbarui agenda ' + nama);
        return { id_agenda: id, message: 'Agenda kalender pendidikan diperbarui.' };
      } else {
        var newId = 'KLD-' + CC.env.uuid().slice(0, 8).toUpperCase();
        payload.id_agenda = newId;
        db().insert(T.KALENDER, [payload]);
        catatAudit(ctx, 'kalender.save', 'Menambahkan agenda ' + nama);
        return { id_agenda: newId, message: 'Agenda kalender pendidikan ditambahkan.' };
      }
    }
  });

  daftarAksi('kalender.delete', {
    roles: EDITOR_R,
    tulis: true,
    fn: function (ctx, p) {
      var id = trimStr(p.id_agenda);
      var row = db().get(T.KALENDER, id);
      if (!row) throw err('NOT_FOUND', 'Agenda tidak ditemukan.');
      db().remove(T.KALENDER, id);
      catatAudit(ctx, 'kalender.delete', 'Menghapus agenda ' + row.nama_agenda);
      return { id_agenda: id, message: 'Agenda berhasil dihapus.' };
    }
  });

  /* ============================================================================
   * 7. PENGATURAN KOP SURAT 3 BARIS + LOGO SEKOLAH & SISTEM (Khusus ADMIN_OPERATOR)
   * ========================================================================== */
  daftarAksi('pengaturan.get', {
    roles: ALL_R,
    tulis: false,
    fn: function () { return ambilPetaPengaturan(); }
  });

  daftarAksi('pengaturan.save', {
    roles: [R.ADMIN_OPERATOR],
    tulis: true,
    fn: function (ctx, p) {
      var now = CC.env.now();
      var allowed = (typeof SETTING_PUBLIK !== 'undefined') ? SETTING_PUBLIK : DEF_SET;
      var payload = Object.assign({}, p);

      // Tangani unggahan logo sekolah dari laptop (simpan data URL kecil untuk cetak instan + cadangan Drive)
      if (payload.logo_data_url) {
        var dUrl = String(payload.logo_data_url);
        if (dUrl.indexOf('data:image/') !== 0) throw err('VALIDATION', 'Format logo harus berupa gambar (PNG/JPG/WebP).');
        if (dUrl.length > 48000) throw err('VALIDATION', 'Ukuran logo terlalu besar. Pilih gambar lebih kecil (maks ~35 KB setelah kompresi).');
        payload.logo_sekolah = dUrl;
        if (CC.env.saveFile) {
          try { CC.env.saveFile(dUrl, 'FOLDER_LOGO', 'logo_sekolah_' + Date.now()); } catch (e) { /* cadangan opsional */ }
        }
      } else if (payload.hapus_logo) {
        payload.logo_sekolah = '';
      }

      var toInsert = [];
      Object.keys(allowed).forEach(function (k) {
        if (payload[k] === undefined) return;
        var val = trimStr(payload[k]);
        if (db().get(T.PENGATURAN, k)) {
          db().update(T.PENGATURAN, k, { nilai: val, diperbarui_pada: now });
        } else {
          toInsert.push({ kunci: k, nilai: val, diperbarui_pada: now });
        }
      });
      if (toInsert.length) db().insert(T.PENGATURAN, toInsert);
      catatAudit(ctx, 'pengaturan.save', 'Memperbarui profil sekolah, kop surat 3 baris & logo');
      return { pengaturan: ambilPetaPengaturan(), message: 'Pengaturan sekolah & kop surat berhasil disimpan.' };
    }
  });

  daftarAksi('sistem.bersihkanCache', {
    roles: [R.ADMIN_OPERATOR],
    tulis: false,
    fn: function () {
      if (CC.env.bersihkanCache) CC.env.bersihkanCache();
      return { message: 'Cache server berhasil disegarkan.' };
    }
  });

  daftarAksi('notif.kuras', {
    roles: ALL_R,
    tulis: false,
    fn: function () { return { diproses: 0 }; }
  });
})();
