/* demo.js — Adaptor Mode Demo Peramban v1.1.0 (3 Lapis Peran, Master Guru, Master Kelas, Kop 3 Baris) */
window.DEMO_SERVER = (function () {
  'use strict';

  var STORE_KEY = 'adm_kelas_demo_db_v11';
  var PK = {
    Pengaturan_Kelas: 'kunci',
    Pengguna: 'id_pengguna',
    Master_Guru: 'id_guru',
    Master_Kelas: 'id_kelas',
    Biodata_Siswa: 'id_siswa',
    Presensi_Harian: 'id_presensi',
    Inventaris_Kelas: 'kode_barang',
    Kalender_Pendidikan: 'id_agenda',
    Antrian_Notif: 'id',
    Log_Audit: 'id'
  };

  function hashDemo(pass, salt) {
    var s = String(pass) + ':' + String(salt);
    var h = 2166136261;
    for (var i = 0; i < s.length; i++) {
      h ^= s.charCodeAt(i);
      h = Math.imul(h, 16777619);
    }
    return 'demo_' + (h >>> 0).toString(16);
  }

  function todayStr() {
    var d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }

  function shiftDate(days) {
    var d = new Date();
    d.setDate(d.getDate() + days);
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }

  function buatSeed() {
    var now = todayStr() + ' 07:30:00';
    var today = todayStr();
    var curMonth = new Date().getMonth() + 1;
    var curYear = new Date().getFullYear();
    var semAktif = curMonth >= 7 ? 'Ganjil' : 'Genap';
    var taAktif = curMonth >= 7 ? (curYear + '/' + (curYear + 1)) : ((curYear - 1) + '/' + curYear);

    var masterGuru = [
      { id_guru: 'GRU-001', nip: '19680915 199403 1 008', nama_lengkap: 'Drs. H. Budi Santoso, M.Pd.', jabatan: 'Kepala Sekolah', mata_pelajaran: 'Manajemen Sekolah', no_hp: '081200001111', status_aktif: 'TRUE', diperbarui_pada: now },
      { id_guru: 'GRU-002', nip: '19850412 201001 2 015', nama_lengkap: 'Sari Dewi, S.Pd.', jabatan: 'Guru Kelas', mata_pelajaran: 'Wali Kelas VI-A', no_hp: '081200002222', status_aktif: 'TRUE', diperbarui_pada: now },
      { id_guru: 'GRU-003', nip: '19880721 201402 1 003', nama_lengkap: 'Andi Pratama, S.Pd.', jabatan: 'Guru Kelas', mata_pelajaran: 'Wali Kelas VI-B', no_hp: '081200003333', status_aktif: 'TRUE', diperbarui_pada: now },
      { id_guru: 'GRU-004', nip: '19901105 201903 1 007', nama_lengkap: 'Budi Hartono, S.Pd.', jabatan: 'Guru Mapel', mata_pelajaran: 'PJOK', no_hp: '081200004444', status_aktif: 'TRUE', diperbarui_pada: now },
      { id_guru: 'GRU-005', nip: '19920214 202012 1 004', nama_lengkap: 'Ahmad Fauzi, S.Pd.I', jabatan: 'Guru Mapel', mata_pelajaran: 'Pendidikan Agama Islam', no_hp: '081200005555', status_aktif: 'TRUE', diperbarui_pada: now }
    ];

    var masterKelas = [
      { id_kelas: 'KLS-6A', nama_kelas: 'Kelas VI-A', tingkat: 'VI', id_guru_wali: 'GRU-002', nama_wali_kelas: 'Sari Dewi, S.Pd.', nip_wali_kelas: '19850412 201001 2 015', tahun_ajaran: taAktif, ruang: 'Ruang 06A', status_aktif: 'TRUE', diperbarui_pada: now },
      { id_kelas: 'KLS-6B', nama_kelas: 'Kelas VI-B', tingkat: 'VI', id_guru_wali: 'GRU-003', nama_wali_kelas: 'Andi Pratama, S.Pd.', nip_wali_kelas: '19880721 201402 1 003', tahun_ajaran: taAktif, ruang: 'Ruang 06B', status_aktif: 'TRUE', diperbarui_pada: now }
    ];

    var siswa = [
      { id_siswa: 'SIS-001', id_kelas: 'KLS-6A', nis: '20260601', nisn: '0134881920', nama_lengkap: 'Ahmad Fauzan Pratama', jenis_kelamin: 'L', tempat_lahir: 'Jakarta', tanggal_lahir: '2014-05-14', agama: 'Islam', alamat_siswa: 'Jl. Kenanga No. 12', nama_ayah: 'Hendra Wijaya', pekerjaan_ayah: 'Wiraswasta', nama_ibu: 'Rina Marlina', pekerjaan_ibu: 'Ibu Rumah Tangga', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Jl. Kenanga No. 12', no_hp_wali: '081234567890', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-002', id_kelas: 'KLS-6A', nis: '20260602', nisn: '0134881921', nama_lengkap: 'Aisyah Putri Maharani', jenis_kelamin: 'P', tempat_lahir: 'Bandung', tanggal_lahir: '2014-08-03', agama: 'Islam', alamat_siswa: 'Komp. Melati Blok C2', nama_ayah: 'Surya Dharma', pekerjaan_ayah: 'PNS', nama_ibu: 'Ratna Dewi', pekerjaan_ibu: 'Guru', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Komp. Melati Blok C2', no_hp_wali: '081345678901', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-003', id_kelas: 'KLS-6A', nis: '20260603', nisn: '0134881922', nama_lengkap: 'Budi Santoso', jenis_kelamin: 'L', tempat_lahir: 'Surabaya', tanggal_lahir: '2014-01-22', agama: 'Islam', alamat_siswa: 'Jl. Flamboyan No. 7', nama_ayah: 'Agus Salim', pekerjaan_ayah: 'Karyawan Swasta', nama_ibu: 'Wati Susanti', pekerjaan_ibu: 'Pedagang', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Jl. Flamboyan No. 7', no_hp_wali: '085678901234', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-004', id_kelas: 'KLS-6A', nis: '20260604', nisn: '0134881923', nama_lengkap: 'Dewi Lestari Ningrum', jenis_kelamin: 'P', tempat_lahir: 'Yogyakarta', tanggal_lahir: '2013-11-09', agama: 'Islam', alamat_siswa: 'Jl. Cendana No. 18', nama_ayah: 'Bambang Tri', pekerjaan_ayah: 'TNI/Polri', nama_ibu: 'Sri Wahyuni', pekerjaan_ibu: 'Perawat', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Jl. Cendana No. 18', no_hp_wali: '081987654321', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-005', id_kelas: 'KLS-6A', nis: '20260605', nisn: '0134881924', nama_lengkap: 'Dimas Saputra Wijaya', jenis_kelamin: 'L', tempat_lahir: 'Semarang', tanggal_lahir: '2014-03-19', agama: 'Islam', alamat_siswa: 'Jl. Merpati No. 5', nama_ayah: 'Eko Prasetyo', pekerjaan_ayah: 'Teknisi', nama_ibu: 'Lilis Suryani', pekerjaan_ibu: 'Penjahit', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Jl. Merpati No. 5', no_hp_wali: '082133445566', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-006', id_kelas: 'KLS-6A', nis: '20260606', nisn: '0134881925', nama_lengkap: 'Nadia Kusuma Wardhani', jenis_kelamin: 'P', tempat_lahir: 'Solo', tanggal_lahir: '2014-06-27', agama: 'Kristen', alamat_siswa: 'Jl. Anggrek Raya No. 21', nama_ayah: 'Daniel Hartono', pekerjaan_ayah: 'Akuntan', nama_ibu: 'Maria Yosephine', pekerjaan_ibu: 'Apoteker', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Jl. Anggrek Raya No. 21', no_hp_wali: '081755667788', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-007', id_kelas: 'KLS-6B', nis: '20260607', nisn: '0134881926', nama_lengkap: 'Rizky Pratama Hidayat', jenis_kelamin: 'L', tempat_lahir: 'Bekasi', tanggal_lahir: '2014-09-11', agama: 'Islam', alamat_siswa: 'Perum Harapan Baru B4', nama_ayah: 'Taufik Hidayat', pekerjaan_ayah: 'Pengemudi', nama_ibu: 'Nurhayati', pekerjaan_ibu: 'Ibu Rumah Tangga', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Perum Harapan Baru B4', no_hp_wali: '085299887766', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now },
      { id_siswa: 'SIS-008', id_kelas: 'KLS-6B', nis: '20260608', nisn: '0134881927', nama_lengkap: 'Siti Aminah Azzahra', jenis_kelamin: 'P', tempat_lahir: 'Bogor', tanggal_lahir: '2014-02-04', agama: 'Islam', alamat_siswa: 'Jl. Mawar No. 9', nama_ayah: 'Rahmatullah', pekerjaan_ayah: 'Pedagang', nama_ibu: 'Halimah', pekerjaan_ibu: 'Guru Mengaji', nama_wali: '', pekerjaan_wali: '', alamat_ortu_wali: 'Jl. Mawar No. 9', no_hp_wali: '087811223344', status_siswa: 'Aktif', url_foto: '', diperbarui_pada: now }
    ];

    var presensi = [];
    var hariKe = 0;
    for (var offset = -14; offset <= 0; offset++) {
      var dStr = shiftDate(offset);
      var dObj = new Date(dStr + 'T00:00:00');
      if (dObj.getDay() === 0 || dObj.getDay() === 6) continue;
      hariKe++;
      var bln = dObj.getMonth() + 1;
      siswa.forEach(function (s, idx) {
        var st = 'H', ket = '';
        if (hariKe === 3 && idx === 2) { st = 'S'; ket = 'Demam, surat dokter terlampir'; }
        else if (hariKe === 5 && idx === 4) { st = 'I'; ket = 'Acara keluarga'; }
        else if (offset === 0 && idx === 2) { st = 'S'; ket = 'Pemulihan flu'; }
        presensi.push({
          id_presensi: dStr + '_' + s.id_siswa, id_kelas: s.id_kelas, tanggal: dStr,
          tahun_ajaran: taAktif, semester: semAktif, bulan: bln, id_siswa: s.id_siswa,
          status: st, keterangan: ket, url_lampiran: '', diinput_oleh: 'Sari Dewi, S.Pd.', waktu_simpan: dStr + ' 07:35:00'
        });
      });
    }

    var inventaris = [
      { kode_barang: 'INV-KLS-001', id_kelas: 'KLS-6A', nama_barang: 'Meja Siswa Kayu Jati', kategori: 'Mebel', jumlah_baik: 28, jumlah_rusak_ringan: 2, jumlah_rusak_berat: 0, satuan: 'Unit', sumber_perolehan: 'BOS', tahun_perolehan: 2024, keterangan: '2 kaki meja perlu pengencangan', url_foto: '', tanggal_cek: today, diperbarui_oleh: 'Sari Dewi, S.Pd.' },
      { kode_barang: 'INV-KLS-002', id_kelas: 'KLS-6A', nama_barang: 'Kursi Siswa', kategori: 'Mebel', jumlah_baik: 27, jumlah_rusak_ringan: 3, jumlah_rusak_berat: 2, satuan: 'Unit', sumber_perolehan: 'BOS', tahun_perolehan: 2024, keterangan: '2 kursi patah sandaran', url_foto: '', tanggal_cek: today, diperbarui_oleh: 'Sari Dewi, S.Pd.' },
      { kode_barang: 'INV-KLS-003', id_kelas: 'KLS-6A', nama_barang: 'Proyektor LCD Epson', kategori: 'Elektronik', jumlah_baik: 1, jumlah_rusak_ringan: 0, jumlah_rusak_berat: 0, satuan: 'Unit', sumber_perolehan: 'BOS', tahun_perolehan: 2025, keterangan: 'Terpasang di plafon tengah', url_foto: '', tanggal_cek: today, diperbarui_oleh: 'Sari Dewi, S.Pd.' },
      { kode_barang: 'INV-KLS-004', id_kelas: 'KLS-6B', nama_barang: 'Papan Tulis Whiteboard', kategori: 'Alat Peraga', jumlah_baik: 2, jumlah_rusak_ringan: 0, jumlah_rusak_berat: 0, satuan: 'Buah', sumber_perolehan: 'Sekolah', tahun_perolehan: 2023, keterangan: 'Kondisi bersih', url_foto: '', tanggal_cek: today, diperbarui_oleh: 'Andi Pratama, S.Pd.' }
    ];

    var ySem = semAktif === 'Ganjil' ? Number(taAktif.slice(0, 4)) : Number(taAktif.slice(5, 9));
    var kalender = [
      { id_agenda: 'KLD-001', tahun_ajaran: taAktif, semester: 'Ganjil', tanggal_mulai: ySem + '-07-13', tanggal_selesai: ySem + '-07-15', kategori: 'Kegiatan Sekolah', nama_agenda: 'MPLS & Hari Pertama Sekolah', kurangi_minggu_efektif: 'TRUE', jumlah_minggu_tidak_efektif: 1, keterangan: 'Pengenalan lingkungan sekolah' },
      { id_agenda: 'KLD-002', tahun_ajaran: taAktif, semester: 'Ganjil', tanggal_mulai: ySem + '-08-17', tanggal_selesai: ySem + '-08-17', kategori: 'Libur Nasional', nama_agenda: 'HUT Kemerdekaan RI', kurangi_minggu_efektif: 'FALSE', jumlah_minggu_tidak_efektif: 0, keterangan: 'Libur nasional' },
      { id_agenda: 'KLD-003', tahun_ajaran: taAktif, semester: 'Ganjil', tanggal_mulai: shiftDate(4), tanggal_selesai: shiftDate(8), kategori: 'Jadwal Ujian', nama_agenda: 'Sumatif Akhir Semester (SAS)', kurangi_minggu_efektif: 'TRUE', jumlah_minggu_tidak_efektif: 1, keterangan: 'Ujian akhir semester' },
      { id_agenda: 'KLD-004', tahun_ajaran: taAktif, semester: 'Ganjil', tanggal_mulai: ySem + '-12-21', tanggal_selesai: ySem + '-12-31', kategori: 'Libur Sekolah', nama_agenda: 'Libur Akhir Semester Ganjil', kurangi_minggu_efektif: 'TRUE', jumlah_minggu_tidak_efektif: 2, keterangan: 'Libur semester' }
    ];

    var pengaturan = [
      { kunci: 'kop_kabupaten', nilai: 'PEMERINTAH KABUPATEN NUSANTARA', diperbarui_pada: now },
      { kunci: 'kop_dinas', nilai: 'DINAS PENDIDIKAN DAN KEBUDAYAAN', diperbarui_pada: now },
      { kunci: 'nama_sekolah', nilai: 'SDN 01 NUSANTARA PAGI', diperbarui_pada: now },
      { kunci: 'alamat_sekolah', nilai: 'Jl. Pendidikan Raya No. 45, Kec. Nusantara • Telp. (021) 3901234', diperbarui_pada: now },
      { kunci: 'logo_sekolah', nilai: '', diperbarui_pada: now },
      { kunci: 'nama_kelas', nilai: 'Kelas VI-A', diperbarui_pada: now },
      { kunci: 'id_kelas_aktif', nilai: 'KLS-6A', diperbarui_pada: now },
      { kunci: 'tahun_ajaran', nilai: taAktif, diperbarui_pada: now },
      { kunci: 'semester_aktif', nilai: semAktif, diperbarui_pada: now },
      { kunci: 'pola_hari_sekolah', nilai: '5', diperbarui_pada: now },
      { kunci: 'nama_wali_kelas', nilai: 'Sari Dewi, S.Pd.', diperbarui_pada: now },
      { kunci: 'nip_wali_kelas', nilai: '19850412 201001 2 015', diperbarui_pada: now },
      { kunci: 'nama_kepsek', nilai: 'Drs. H. Budi Santoso, M.Pd.', diperbarui_pada: now },
      { kunci: 'nip_kepsek', nilai: '19680915 199403 1 008', diperbarui_pada: now },
      { kunci: 'kota_surat', nilai: 'Nusantara', diperbarui_pada: now }
    ];

    var pengguna = [
      { id_pengguna: 'USR-001', id_guru: '', nama_lengkap: 'Operator Sekolah', username_email: 'admin', peran: 'ADMIN_OPERATOR', mata_pelajaran: 'Admin / Operator Utama', id_kelas: '', hash_sandi: hashDemo('123456', 's0'), salt_sandi: 's0', status_aktif: 'TRUE', dibuat_pada: now },
      { id_pengguna: 'USR-002', id_guru: 'GRU-002', nama_lengkap: 'Sari Dewi, S.Pd.', username_email: 'wali', peran: 'GURU_KELAS', mata_pelajaran: 'Wali Kelas VI-A', id_kelas: 'KLS-6A', hash_sandi: hashDemo('123456', 's1'), salt_sandi: 's1', status_aktif: 'TRUE', dibuat_pada: now },
      { id_pengguna: 'USR-003', id_guru: 'GRU-004', nama_lengkap: 'Budi Hartono, S.Pd.', username_email: 'mapel', peran: 'GURU_MAPEL', mata_pelajaran: 'PJOK', id_kelas: '', hash_sandi: hashDemo('123456', 's2'), salt_sandi: 's2', status_aktif: 'TRUE', dibuat_pada: now }
    ];

    return {
      Pengaturan_Kelas: pengaturan,
      Pengguna: pengguna,
      Master_Guru: masterGuru,
      Master_Kelas: masterKelas,
      Biodata_Siswa: siswa,
      Presensi_Harian: presensi,
      Inventaris_Kelas: inventaris,
      Kalender_Pendidikan: kalender,
      Antrian_Notif: [],
      Log_Audit: []
    };
  }

  var state = null, props = {};
  function muatState() {
    if (state) return state;
    try {
      var raw = sessionStorage.getItem(STORE_KEY);
      if (raw) { state = JSON.parse(raw); return state; }
    } catch (e) { }
    state = buatSeed();
    simpanState();
    return state;
  }
  function simpanState() { try { sessionStorage.setItem(STORE_KEY, JSON.stringify(state)); } catch (e) { } }

  var demoDB = {
    all: function (t) { return (muatState()[t] || []).slice(); },
    get: function (t, id) {
      var arr = muatState()[t] || [], pk = PK[t] || 'id';
      for (var i = 0; i < arr.length; i++) if (String(arr[i][pk]) === String(id)) return arr[i];
      return null;
    },
    insert: function (t, rows) {
      var st = muatState(); st[t] = st[t] || [];
      rows.forEach(function (r) { st[t].push(Object.assign({}, r)); });
      simpanState();
    },
    update: function (t, id, patch) {
      var st = muatState(), arr = st[t] || [], pk = PK[t] || 'id';
      for (var i = 0; i < arr.length; i++) {
        if (String(arr[i][pk]) === String(id)) { Object.assign(arr[i], patch); simpanState(); return; }
      }
      throw new Error('Data tidak ditemukan di ' + t);
    },
    remove: function (t, id) {
      var st = muatState(), arr = st[t] || [], pk = PK[t] || 'id';
      st[t] = arr.filter(function (r) { return String(r[pk]) !== String(id); });
      simpanState();
      return true;
    }
  };

  function pasangEnvDemo() {
    CC.env = {
      db: demoDB,
      lock: function (fn) { return fn(); },
      now: function () { return todayStr() + ' ' + new Date().toTimeString().slice(0, 8); },
      today: todayStr,
      uuid: function () { return 'demo-' + Math.random().toString(36).slice(2, 10) + Date.now().toString(36); },
      prop: function (k, d) { return props[k] !== undefined ? props[k] : (d || ''); },
      setProp: function (k, v) { props[k] = String(v); },
      delProp: function (k) { delete props[k]; },
      hashPass: hashDemo,
      samaAman: function (a, b) { return String(a) === String(b); },
      sandiAcak: function () { return 'Demo' + Math.floor(1000 + Math.random() * 9000); },
      signSession: function (u) { return btoa(unescape(encodeURIComponent(JSON.stringify(u)))) + '.demo'; },
      verifySession: function (t) {
        try {
          var p = String(t || '').split('.');
          if (p.length !== 2 || p[1] !== 'demo') return null;
          return JSON.parse(decodeURIComponent(escape(atob(p[0]))));
        } catch (e) { return null; }
      },
      revokeUser: function () { },
      saveFile: function (dataUrl) { return dataUrl; },
      bersihkanCache: function () { },
      antreanBaru: function () { },
      galat: function (code, msg, fields) { var e = new Error(msg); e.code = code; e.fields = fields; return e; }
    };

    CC.A['migrasi.pindai'] = {
      roles: ['ADMIN_OPERATOR'], tulis: false,
      fn: function (ctx, p) {
        if (!p.source_id_or_url) throw CC.env.galat('VALIDATION', 'Masukkan ID atau URL Spreadsheet lama terlebih dahulu.');
        return {
          dryRun: true, nama_sumber: 'Simulasi Spreadsheet Lama (Mode Demo)',
          ringkasan: [
            { tab: 'Master_Guru', sumber: 5, inserted: 1, updated: 0, skipped: 4 },
            { tab: 'Master_Kelas', sumber: 2, inserted: 0, updated: 0, skipped: 2 },
            { tab: 'Biodata_Siswa', sumber: 10, inserted: 2, updated: 1, skipped: 7 },
            { tab: 'Presensi_Harian', sumber: 64, inserted: 16, updated: 0, skipped: 48 }
          ],
          message: 'Pemindaian Dry-Run (Mode Demo) selesai. Belum ada data yang diubah.'
        };
      }
    };
    CC.A['migrasi.jalankan'] = {
      roles: ['ADMIN_OPERATOR'], tulis: true,
      fn: function (ctx, p) {
        if (!p.source_id_or_url) throw CC.env.galat('VALIDATION', 'Masukkan ID atau URL Spreadsheet lama terlebih dahulu.');
        return {
          dryRun: false, nama_sumber: 'Simulasi Spreadsheet Lama (Mode Demo)',
          ringkasan: [
            { tab: 'Master_Guru', sumber: 5, inserted: 1, updated: 0, skipped: 4 },
            { tab: 'Master_Kelas', sumber: 2, inserted: 0, updated: 0, skipped: 2 },
            { tab: 'Biodata_Siswa', sumber: 10, inserted: 2, updated: 1, skipped: 7 },
            { tab: 'Presensi_Harian', sumber: 64, inserted: 16, updated: 0, skipped: 48 }
          ],
          message: 'Simulasi Delta-Sync berhasil!'
        };
      }
    };
  }

  return {
    reset: function () { sessionStorage.removeItem(STORE_KEY); state = null; },
    handle: function (req) {
      var t0 = performance.now();
      pasangEnvDemo();
      return new Promise(function (resolve) {
        setTimeout(function () {
          var res;
          if (req.action === 'batch') {
            var calls = (req.payload && req.payload.calls) || [];
            res = { ok: true, data: calls.slice(0, 10).map(function (c) { return CC.handle({ action: c.action, token: req.token, payload: c.payload || {} }); }) };
          } else {
            var p = Object.assign({}, req.payload || {});
            var sesudah = p._sesudah; delete p._sesudah; delete p._reqId; delete p._fresh;
            res = CC.handle({ action: req.action, token: req.token, payload: p });
            if (res.ok && sesudah) {
              var tok = (res.data && res.data.token) || req.token;
              res.sesudah = sesudah.map(function (c) { return CC.handle({ action: c[0], token: tok, payload: c[1] || {} }); });
            }
          }
          res.ms = Math.max(4, Math.round(performance.now() - t0));
          res.v = '1.1.0-demo';
          resolve(res);
        }, 45);
      });
    }
  };
})();
