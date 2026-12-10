/* excel.js — Pembaca & Penulis Excel Ringan Tanpa CDN (.xlsx, .xls, .csv, & Tempel Langsung dari Excel) */
window.AdmExcel = (function () {
  'use strict';

  /* ---------- 1. ZIP / DEFLATE-RAW READER MURNI UNTUK .XLSX ---------- */
  function readU16(v, o) { return v.getUint16(o, true); }
  function readU32(v, o) { return v.getUint32(o, true); }

  function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') {
      return Promise.reject(new Error('Browser Anda belum mendukung pembacaan .xlsx langsung. Simpan file Excel sebagai .csv atau tempel langsung dari Excel.'));
    }
    var ds = new DecompressionStream('deflate-raw');
    var writer = ds.writable.getWriter();
    writer.write(bytes);
    writer.close();
    return new Response(ds.readable).arrayBuffer().then(function (ab) { return new Uint8Array(ab); });
  }

  function unzipXlsx(arrayBuffer) {
    var u8 = new Uint8Array(arrayBuffer);
    var dv = new DataView(arrayBuffer);
    // Cari End of Central Directory (0x06054b50)
    var eocd = -1;
    for (var i = u8.length - 22; i >= Math.max(0, u8.length - 65558); i--) {
      if (readU32(dv, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd === -1) return Promise.reject(new Error('Berkas .xlsx tidak valid (bukan arsip ZIP).'));

    var totalEntries = readU16(dv, eocd + 10);
    var cdOffset = readU32(dv, eocd + 16);
    var td = new TextDecoder('utf-8');
    var entries = {};
    var pos = cdOffset;

    for (var n = 0; n < totalEntries; n++) {
      if (readU32(dv, pos) !== 0x02014b50) break;
      var method = readU16(dv, pos + 10);
      var compSize = readU32(dv, pos + 20);
      var nameLen = readU16(dv, pos + 28);
      var extraLen = readU16(dv, pos + 30);
      var commentLen = readU16(dv, pos + 32);
      var localOffset = readU32(dv, pos + 42);
      var name = td.decode(u8.subarray(pos + 46, pos + 46 + nameLen));
      entries[name] = { method: method, compSize: compSize, localOffset: localOffset };
      pos += 46 + nameLen + extraLen + commentLen;
    }

    function readTextEntry(name) {
      var e = entries[name];
      if (!e) return Promise.resolve('');
      var lp = e.localOffset;
      var fnLen = readU16(dv, lp + 26);
      var exLen = readU16(dv, lp + 28);
      var dataStart = lp + 30 + fnLen + exLen;
      var raw = u8.subarray(dataStart, dataStart + e.compSize);
      if (e.method === 0) return Promise.resolve(td.decode(raw));
      if (e.method === 8) return inflateRaw(raw).then(function (out) { return td.decode(out); });
      return Promise.reject(new Error('Metode kompresi ZIP tidak didukung: ' + e.method));
    }

    var sheetPath = Object.keys(entries).find(function (k) { return /^xl\/worksheets\/sheet1\.xml$/i.test(k); })
      || Object.keys(entries).find(function (k) { return /^xl\/worksheets\/sheet\d+\.xml$/i.test(k); });
    if (!sheetPath) return Promise.reject(new Error('Worksheet tidak ditemukan di dalam file .xlsx.'));

    return Promise.all([
      readTextEntry('xl/sharedStrings.xml'),
      readTextEntry(sheetPath)
    ]).then(function (parts) {
      return parseXlsxXml(parts[0], parts[1]);
    });
  }

  function colToIndex(ref) {
    var m = String(ref || '').match(/^([A-Z]+)/i);
    if (!m) return 0;
    var s = m[1].toUpperCase(), idx = 0;
    for (var i = 0; i < s.length; i++) idx = idx * 26 + (s.charCodeAt(i) - 64);
    return idx - 1;
  }

  function parseXlsxXml(sharedXml, sheetXml) {
    var parser = new DOMParser();
    var shared = [];
    if (sharedXml) {
      var sDoc = parser.parseFromString(sharedXml, 'application/xml');
      var sis = sDoc.getElementsByTagName('si');
      for (var i = 0; i < sis.length; i++) {
        var ts = sis[i].getElementsByTagName('t');
        var txt = '';
        for (var j = 0; j < ts.length; j++) txt += ts[j].textContent || '';
        shared.push(txt);
      }
    }

    var doc = parser.parseFromString(sheetXml, 'application/xml');
    var rowNodes = doc.getElementsByTagName('row');
    var matrix = [];
    for (var r = 0; r < rowNodes.length; r++) {
      var cells = rowNodes[r].getElementsByTagName('c');
      var arr = [];
      for (var c = 0; c < cells.length; c++) {
        var cell = cells[c];
        var ref = cell.getAttribute('r');
        var colIdx = ref ? colToIndex(ref) : c;
        var type = cell.getAttribute('t') || '';
        var val = '';
        if (type === 's') {
          var vNode = cell.getElementsByTagName('v')[0];
          val = vNode ? (shared[parseInt(vNode.textContent, 10)] || '') : '';
        } else if (type === 'inlineStr') {
          var tNode = cell.getElementsByTagName('t')[0];
          val = tNode ? (tNode.textContent || '') : '';
        } else {
          var vN = cell.getElementsByTagName('v')[0];
          val = vN ? (vN.textContent || '') : '';
        }
        arr[colIdx] = String(val).trim();
      }
      if (arr.some(function (x) { return x && x.trim() !== ''; })) matrix.push(arr);
    }
    return matrix;
  }

  /* ---------- 2. PARSER CSV / TSV / HTML-XLS ---------- */
  function parseDelimited(text) {
    var clean = String(text || '').replace(/^\uFEFF/, '').trim();
    if (!clean) return [];
    // Cek bila HTML table (.xls ekspor HTML)
    if (/<table[\s>]/i.test(clean) && typeof DOMParser !== 'undefined') {
      var doc = new DOMParser().parseFromString(clean, 'text/html');
      var trs = doc.querySelectorAll('table tr');
      var outHtml = [];
      trs.forEach(function (tr) {
        var cols = [];
        tr.querySelectorAll('th,td').forEach(function (td) { cols.push(td.textContent.trim()); });
        if (cols.some(Boolean)) outHtml.push(cols);
      });
      if (outHtml.length) return outHtml;
    }

    var firstLine = clean.split(/\r?\n/)[0] || '';
    var delim = firstLine.indexOf('\t') > -1 ? '\t' : ((firstLine.split(';').length > firstLine.split(',').length) ? ';' : ',');
    var rows = [], row = [], cur = '', inQ = false;
    for (var i = 0; i < clean.length; i++) {
      var ch = clean[i], nxt = clean[i + 1];
      if (inQ) {
        if (ch === '"' && nxt === '"') { cur += '"'; i++; }
        else if (ch === '"') inQ = false;
        else cur += ch;
      } else {
        if (ch === '"') inQ = true;
        else if (ch === delim) { row.push(cur.trim()); cur = ''; }
        else if (ch === '\n' || ch === '\r') {
          if (ch === '\r' && nxt === '\n') i++;
          row.push(cur.trim());
          if (row.some(Boolean)) rows.push(row);
          row = []; cur = '';
        } else cur += ch;
      }
    }
    row.push(cur.trim());
    if (row.some(Boolean)) rows.push(row);
    return rows;
  }

  /* ---------- 3. PEMETAAN KOLOM EXCEL -> SKEMA BIODATA SISWA ---------- */
  var HEADER_MAP = {
    nis: ['nis', 'no induk', 'nomor induk', 'no_induk'],
    nisn: ['nisn'],
    nama_lengkap: ['nama lengkap', 'nama siswa', 'nama_lengkap', 'nama'],
    jenis_kelamin: ['l/p', 'jk', 'jenis kelamin', 'jenis_kelamin', 'gender'],
    kelas: ['kelas', 'id_kelas', 'rombel', 'nama kelas'],
    tempat_lahir: ['tempat lahir', 'tempat_lahir'],
    tanggal_lahir: ['tanggal lahir', 'tanggal_lahir', 'tgl lahir'],
    agama: ['agama'],
    alamat_siswa: ['alamat siswa', 'alamat_siswa', 'alamat'],
    nama_ayah: ['nama ayah', 'nama_ayah', 'ayah', 'orang tua', 'nama orang tua'],
    pekerjaan_ayah: ['pekerjaan ayah', 'pekerjaan_ayah', 'pekerjaan'],
    nama_ibu: ['nama ibu', 'nama_ibu', 'ibu'],
    pekerjaan_ibu: ['pekerjaan ibu', 'pekerjaan_ibu'],
    nama_wali: ['nama wali', 'nama_wali', 'wali'],
    pekerjaan_wali: ['pekerjaan wali', 'pekerjaan_wali'],
    alamat_ortu_wali: ['alamat ortu', 'alamat orang tua', 'alamat wali', 'alamat_ortu_wali'],
    no_hp_wali: ['no hp', 'no hp wali', 'no wa', 'wa wali', 'telepon', 'hp', 'no_hp_wali'],
    status_siswa: ['status', 'status siswa', 'status_siswa']
  };

  function konversiKeSiswa(matrix) {
    if (!matrix || !matrix.length) return [];
    var first = matrix[0].map(function (c) { return String(c || '').toLowerCase().trim(); });
    var colMap = {};
    var punyaHeader = false;

    Object.keys(HEADER_MAP).forEach(function (field) {
      var aliases = HEADER_MAP[field];
      for (var i = 0; i < first.length; i++) {
        if (aliases.indexOf(first[i]) > -1) {
          colMap[field] = i;
          punyaHeader = true;
          break;
        }
      }
    });

    var startRow = punyaHeader ? 1 : 0;
    if (!punyaHeader) {
      // Fallback urutan standar jika pengguna menempel tanpa baris judul
      colMap = { nis: 0, nisn: 1, nama_lengkap: 2, jenis_kelamin: 3, nama_ayah: 4, pekerjaan_ayah: 5, alamat_ortu_wali: 6, no_hp_wali: 7, kelas: 8 };
    }

    var out = [];
    for (var r = startRow; r < matrix.length; r++) {
      var row = matrix[r];
      var get = function (f) { return colMap[f] !== undefined && row[colMap[f]] !== undefined ? String(row[colMap[f]]).trim() : ''; };
      var nis = get('nis');
      var nama = get('nama_lengkap');
      if (!nis || !nama) continue;
      out.push({
        nis: nis,
        nisn: get('nisn'),
        nama_lengkap: nama,
        jenis_kelamin: get('jenis_kelamin') || 'L',
        kelas: get('kelas'),
        tempat_lahir: get('tempat_lahir'),
        tanggal_lahir: get('tanggal_lahir'),
        agama: get('agama') || 'Islam',
        alamat_siswa: get('alamat_siswa') || get('alamat_ortu_wali'),
        nama_ayah: get('nama_ayah'),
        pekerjaan_ayah: get('pekerjaan_ayah'),
        nama_ibu: get('nama_ibu'),
        pekerjaan_ibu: get('pekerjaan_ibu'),
        nama_wali: get('nama_wali'),
        pekerjaan_wali: get('pekerjaan_wali'),
        alamat_ortu_wali: get('alamat_ortu_wali') || get('alamat_siswa'),
        no_hp_wali: get('no_hp_wali'),
        status_siswa: get('status_siswa') || 'Aktif'
      });
    }
    return out;
  }

  function bacaFileSiswa(file) {
    var name = String((file && file.name) || '').toLowerCase();
    if (name.endsWith('.xlsx')) {
      return file.arrayBuffer().then(unzipXlsx).then(konversiKeSiswa);
    }
    return file.text().then(parseDelimited).then(konversiKeSiswa);
  }

  function bacaTeksSiswa(teks) {
    return konversiKeSiswa(parseDelimited(teks));
  }

  /* ---------- 4. EKSPOR EXCEL (.XLS FORMAT RESMI ANTI HILANG NOL) & TEMPLATE ---------- */
  function escHtml(v) {
    return String(v === undefined || v === null ? '' : v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function eksporExcel(namaFile, headers, rows, judulSheet) {
    var thead = '<tr>' + headers.map(function (h) {
      return '<th style="background:#0E3B4C;color:#FFFFFF;font-weight:bold;border:1px solid #333;padding:6px">' + escHtml(h) + '</th>';
    }).join('') + '</tr>';
    var tbody = rows.map(function (r) {
      return '<tr>' + r.map(function (v) {
        return '<td style="border:1px solid #999;padding:5px;mso-number-format:\'\\@\'">' + escHtml(v) + '</td>';
      }).join('') + '</tr>';
    }).join('');
    var html = '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">' +
      '<head><meta charset="utf-8"><title>' + escHtml(judulSheet || namaFile) + '</title></head>' +
      '<body><table><thead>' + thead + '</thead><tbody>' + tbody + '</tbody></table></body></html>';
    var blob = new Blob(['\uFEFF' + html], { type: 'application/vnd.ms-excel;charset=utf-8;' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = namaFile.endsWith('.xls') ? namaFile : (namaFile + '.xls');
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 300);
  }

  function unduhTemplateSiswa(namaKelasContoh) {
    var headers = [
      'NIS', 'NISN', 'Nama Lengkap', 'L/P', 'Kelas', 'Tempat Lahir', 'Tanggal Lahir',
      'Agama', 'Alamat Siswa', 'Nama Ayah', 'Pekerjaan Ayah', 'Nama Ibu', 'Pekerjaan Ibu',
      'Alamat Ortu', 'No HP Wali', 'Status'
    ];
    var contoh = [
      ['20260611', '0134882001', 'Contoh Siswa Pertama', 'L', namaKelasContoh || 'Kelas VI-A', 'Jakarta', '2014-05-12', 'Islam', 'Jl. Merdeka No. 10', 'Hadi Santoso', 'Wiraswasta', 'Siti Rahma', 'Ibu Rumah Tangga', 'Jl. Merdeka No. 10', '081234567890', 'Aktif'],
      ['20260612', '0134882002', 'Contoh Siswa Kedua', 'P', namaKelasContoh || 'Kelas VI-A', 'Bandung', '2014-09-20', 'Islam', 'Jl. Melati No. 5', 'Bambang Wijaya', 'PNS', 'Dewi Sartika', 'Guru', 'Jl. Melati No. 5', '081398765432', 'Aktif']
    ];
    eksporExcel('Template-Impor-Siswa-Adm-Kelas.xls', headers, contoh, 'Template Siswa');
  }

  return {
    bacaFileSiswa: bacaFileSiswa,
    bacaTeksSiswa: bacaTeksSiswa,
    konversiKeSiswa: konversiKeSiswa,
    unzipXlsx: unzipXlsx,
    parseDelimited: parseDelimited,
    eksporExcel: eksporExcel,
    unduhTemplateSiswa: unduhTemplateSiswa
  };
})();
