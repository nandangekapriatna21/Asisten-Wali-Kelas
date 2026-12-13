// ============================================================================
// BACKEND GOOGLE APPS SCRIPT: ASISTEN WALI KELAS PRO (EDISI UMUM / MULTI-USER)
// Sinkronisasi 2 Arah (JSONP & POST) untuk 11 Tab Administrasi Wali Kelas
// Termasuk Penandaan Hari Libur & Pewarnaan Merah Kolom pada Kehadiran_Harian
// ============================================================================

function doGet(e) {
  var params = e ? e.parameter : {};
  var callback = params.callback;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets(ss);

    var result = {
      success: true,
      profil: readProfil(ss),
      siswa: readSiswa(ss),
      organisasi: readOrganisasi(ss),
      denah: readDenah(ss),
      jadwalPelajaran: readJadwalPelajaran(ss),
      kasus: readKasus(ss),
      kehadiranHarian: readKehadiranHarian(ss),
      hariLibur: readHariLibur(ss),
      kehadiran: readKehadiran(ss),
      kasSiswa: readKasSiswa(ss),
      kas: readKas(ss),
      inventaris: readInventaris(ss)
    };

    var out = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + '(' + out + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    var errOut = JSON.stringify({ success: false, error: err.toString() });
    if (callback) {
      return ContentService.createTextOutput(callback + '(' + errOut + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(errOut).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    var raw = "";
    if (e.parameter && e.parameter.data) raw = e.parameter.data;
    else if (e.postData && e.postData.contents) raw = e.postData.contents;

    var payload = JSON.parse(raw);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets(ss);

    if (payload.profil) writeProfil(ss, payload.profil);
    if (Array.isArray(payload.siswa)) writeSiswa(ss, payload.siswa);
    if (Array.isArray(payload.organisasi)) writeOrganisasi(ss, payload.organisasi);
    if (Array.isArray(payload.denah)) writeDenah(ss, payload.denah);
    if (Array.isArray(payload.jadwalPelajaran)) writeJadwalPelajaran(ss, payload.jadwalPelajaran);
    if (Array.isArray(payload.kasus)) writeKasus(ss, payload.kasus);
    if (payload.hariLibur && typeof payload.hariLibur === 'object') {
      writeHariLibur(ss, payload.hariLibur);
    }
    if (payload.kehadiranHarian && typeof payload.kehadiranHarian === 'object') {
      writeKehadiranHarian(ss, payload.kehadiranHarian, payload.siswa, payload.hariLibur);
    }
    if (Array.isArray(payload.kehadiran)) writeKehadiran(ss, payload.kehadiran);
    if (Array.isArray(payload.kasSiswa)) writeKasSiswa(ss, payload.kasSiswa, payload.siswa);
    if (Array.isArray(payload.kas)) writeKas(ss, payload.kas);
    if (Array.isArray(payload.inventaris)) writeInventaris(ss, payload.inventaris);

    return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Sinkronisasi Wali Kelas berhasil!" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function ensureAllSheets(ss) {
  var specs = [
    { name: "Profil_Wali", headers: ["Parameter", "Nilai"], color: "#dbeafe" },
    { name: "Data_Siswa", headers: ["No", "NISN", "Nama_Lengkap", "JK", "TTL", "Alamat", "Nama_Ortu", "No_WA_Ortu", "Status_Bantuan", "Catatan_Khusus"], color: "#d1fae5" },
    { name: "Organisasi_Piket", headers: ["ID", "Kategori", "Jabatan_Hari", "NISN", "Nama_Siswa", "JK"], color: "#fef3c7" },
    { name: "Denah_Duduk", headers: ["No_Meja", "Baris", "Kolom", "Kursi_Kiri_NISN", "Kursi_Kiri_Nama", "Kursi_Kanan_NISN", "Kursi_Kanan_Nama"], color: "#cffafe" },
    { name: "Jadwal_Pelajaran", headers: ["ID", "Hari", "Jam_Ke", "Waktu", "Mata_Pelajaran", "Guru_Mapel"], color: "#e0f2fe" },
    { name: "Buku_Kasus", headers: ["ID_Kasus", "Tanggal", "NISN", "Nama_Siswa", "Jenis", "Kategori", "Poin", "Kronologi", "Tindak_Lanjut", "Status"], color: "#fee2e2" },
    { name: "Kehadiran_Harian", headers: ["No", "NISN", "Nama_Siswa", "Total_H", "Total_S", "Total_I", "Total_A", "Total_T", "Total_Libur"], color: "#c7d2fe" },
    { name: "Rekap_Kehadiran", headers: ["ID", "Bulan", "NISN", "Nama_Siswa", "Hadir", "Sakit", "Izin", "Alpa", "Terlambat", "Persentase_Hadir", "Catatan_Wali"], color: "#e0e7ff" },
    { name: "Kas_Siswa_Mingguan", headers: ["No", "NISN", "Nama_Siswa", "Pekan 1", "Pekan 2", "Pekan 3", "Pekan 4", "Total_Bayar", "Sudah_Disetor_Wali", "Belum_Disetor_Bendahara"], color: "#dcfce7" },
    { name: "Kas_Kelas", headers: ["ID_Transaksi", "Tanggal", "Jenis", "Kategori", "Keterangan", "Nominal", "Saldo_Berjalan"], color: "#ccfbf1" },
    { name: "Inventaris_Kelas", headers: ["Kode_Barang", "Nama_Barang", "Jumlah", "Kondisi", "Keterangan"], color: "#f3e8ff" },
    { name: "Hari_Libur", headers: ["Tanggal", "Jenis_Libur", "Keterangan"], color: "#fee2e2" }
  ];
  specs.forEach(function(sp) {
    var sh = ss.getSheetByName(sp.name);
    if (!sh) {
      sh = ss.insertSheet(sp.name);
      sh.getRange(1, 1, 1, sp.headers.length).setValues([sp.headers]).setFontWeight("bold").setBackground(sp.color);
      sh.setFrozenRows(1);
    }
  });
}

function readHariLibur(ss) {
  var sh = ss.getSheetByName("Hari_Libur");
  if (!sh) return {};
  var vals = sh.getDataRange().getValues();
  var map = {};
  for (var i = 1; i < vals.length; i++) {
    var rawTgl = vals[i][0];
    var tglStr = "";
    if (rawTgl instanceof Date) {
      tglStr = Utilities.formatDate(rawTgl, Session.getScriptTimeZone(), "yyyy-MM-dd");
    } else {
      tglStr = String(rawTgl || "").trim();
    }
    if (/^\d{4}-\d{2}-\d{2}$/.test(tglStr)) {
      map[tglStr] = {
        reason: String(vals[i][1] || "Hari Libur").trim(),
        note: String(vals[i][2] || "").trim()
      };
    }
  }
  return map;
}

function writeHariLibur(ss, liburMap) {
  var sh = ss.getSheetByName("Hari_Libur");
  if (!sh) sh = ss.insertSheet("Hari_Libur");
  sh.clearContents();
  var dates = Object.keys(liburMap || {}).sort();
  var rows = [["Tanggal", "Jenis_Libur", "Keterangan"]];
  dates.forEach(function(d) {
    var info = liburMap[d] || {};
    rows.push([d, info.reason || "Hari Libur", info.note || "-"]);
  });
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#fee2e2");
}

function readProfil(ss) {
  var sh = ss.getSheetByName("Profil_Wali");
  var vals = sh.getDataRange().getValues();
  var obj = {
    namaWali: "Nama Wali Kelas, S.Pd.",
    nip: "-",
    kelas: "7A",
    tahunAjaran: "2026/2027",
    semester: "Ganjil",
    sekolah: "SMP Negeri 1 Nusantara",
    jamMasuk: "07:00 WIB",
    iuranKasMingguan: 2000,
    linkGrupMurid: "",
    linkGrupOrtu: ""
  };
  for (var i = 1; i < vals.length; i++) {
    var k = String(vals[i][0] || "").trim();
    var v = String(vals[i][1] || "").trim();
    if (k && v) obj[k] = v;
  }
  return obj;
}

function writeProfil(ss, p) {
  var sh = ss.getSheetByName("Profil_Wali");
  sh.clearContents();
  var rows = [["Parameter", "Nilai"]];
  Object.keys(p).forEach(function(k) {
    if (k !== "pin") rows.push([k, p[k]]);
  });
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 1, 1, 2).setFontWeight("bold").setBackground("#dbeafe");
}

function readSiswa(ss) {
  var sh = ss.getSheetByName("Data_Siswa");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[2]) continue;
    list.push({
      nisn: String(r[1] || "-").trim(),
      nama: String(r[2] || "").trim(),
      jk: String(r[3] || "L").trim().toUpperCase().startsWith("P") ? "P" : "L",
      ttl: String(r[4] || "-").trim(),
      alamat: String(r[5] || "-").trim(),
      namaOrtu: String(r[6] || "-").trim(),
      waOrtu: String(r[7] || "").trim(),
      bantuan: String(r[8] || "Reguler").trim(),
      catatan: String(r[9] || "-").trim()
    });
  }
  return list;
}

function writeSiswa(ss, list) {
  var sh = ss.getSheetByName("Data_Siswa");
  sh.clearContents();
  var rows = [["No", "NISN", "Nama_Lengkap", "JK", "TTL", "Alamat", "Nama_Ortu", "No_WA_Ortu", "Status_Bantuan", "Catatan_Khusus"]];
  list.forEach(function(s, idx) {
    rows.push([idx + 1, s.nisn || "-", s.nama || "", s.jk || "L", s.ttl || "-", s.alamat || "-", s.namaOrtu || "-", s.waOrtu || "", s.bantuan || "Reguler", s.catatan || "-"]);
  });
  sh.getRange(1, 1, rows.length, 10).setValues(rows);
  sh.getRange(1, 1, 1, 10).setFontWeight("bold").setBackground("#d1fae5");
}

function readOrganisasi(ss) {
  var sh = ss.getSheetByName("Organisasi_Piket");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[2] && !r[4]) continue;
    list.push({ id: String(r[0] || ("org_" + i)), kategori: String(r[1] || "Pengurus"), jabatan: String(r[2] || ""), nisn: String(r[3] || ""), nama: String(r[4] || ""), jk: String(r[5] || "") });
  }
  return list;
}

function writeOrganisasi(ss, list) {
  var sh = ss.getSheetByName("Organisasi_Piket");
  sh.clearContents();
  var rows = [["ID", "Kategori", "Jabatan_Hari", "NISN", "Nama_Siswa", "JK"]];
  list.forEach(function(o, idx) { rows.push([o.id || ("org_" + (idx + 1)), o.kategori, o.jabatan, o.nisn || "-", o.nama, o.jk || ""]); });
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  sh.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#fef3c7");
}

function readDenah(ss) {
  var sh = ss.getSheetByName("Denah_Duduk");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0]) continue;
    list.push({
      meja: Number(r[0]), baris: Number(r[1]), kolom: Number(r[2]),
      kiriNisn: String(r[3] || ""), kiriNama: String(r[4] || ""),
      kananNisn: String(r[5] || ""), kananNama: String(r[6] || "")
    });
  }
  return list;
}

function writeDenah(ss, list) {
  var sh = ss.getSheetByName("Denah_Duduk");
  sh.clearContents();
  var rows = [["No_Meja", "Baris", "Kolom", "Kursi_Kiri_NISN", "Kursi_Kiri_Nama", "Kursi_Kanan_NISN", "Kursi_Kanan_Nama"]];
  list.forEach(function(d) {
    rows.push([d.meja, d.baris, d.kolom, d.kiriNisn || "", d.kiriNama || "", d.kananNisn || "", d.kananNama || ""]);
  });
  sh.getRange(1, 1, rows.length, 7).setValues(rows);
  sh.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#cffafe");
}

function readJadwalPelajaran(ss) {
  var sh = ss.getSheetByName("Jadwal_Pelajaran");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[1] || !r[4]) continue;
    list.push({
      id: String(r[0] || ("jp_" + i)), hari: String(r[1] || ""), jamKe: String(r[2] || ""),
      waktu: String(r[3] || ""), mapel: String(r[4] || ""), guru: String(r[5] || "-")
    });
  }
  return list;
}

function writeJadwalPelajaran(ss, list) {
  var sh = ss.getSheetByName("Jadwal_Pelajaran");
  sh.clearContents();
  var rows = [["ID", "Hari", "Jam_Ke", "Waktu", "Mata_Pelajaran", "Guru_Mapel"]];
  list.forEach(function(j, idx) {
    rows.push([j.id || ("jp_" + (idx + 1)), j.hari, j.jamKe, j.waktu || "-", j.mapel, j.guru || "-"]);
  });
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  sh.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#e0f2fe");
}

function readKasus(ss) {
  var sh = ss.getSheetByName("Buku_Kasus");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[3]) continue;
    var tgl = r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(r[1] || "");
    list.push({
      id: String(r[0] || ("ks_" + i)), tanggal: tgl, nisn: String(r[2] || "-"), nama: String(r[3] || ""),
      jenis: String(r[4] || "Pelanggaran"), kategori: String(r[5] || "Kedisiplinan"), poin: Number(r[6] || 0),
      kronologi: String(r[7] || "-"), tindakLanjut: String(r[8] || "-"), status: String(r[9] || "Proses")
    });
  }
  return list;
}

function writeKasus(ss, list) {
  var sh = ss.getSheetByName("Buku_Kasus");
  sh.clearContents();
  var rows = [["ID_Kasus", "Tanggal", "NISN", "Nama_Siswa", "Jenis", "Kategori", "Poin", "Kronologi", "Tindak_Lanjut", "Status"]];
  list.forEach(function(k, idx) {
    rows.push([k.id || ("ks_" + (idx + 1)), k.tanggal, k.nisn || "-", k.nama, k.jenis, k.kategori, Number(k.poin || 0), k.kronologi, k.tindakLanjut, k.status]);
  });
  sh.getRange(1, 1, rows.length, 10).setValues(rows);
  sh.getRange(1, 1, 1, 10).setFontWeight("bold").setBackground("#fee2e2");
}

function readKehadiranHarian(ss) {
  var sh = ss.getSheetByName("Kehadiran_Harian");
  if (!sh) return {};
  var vals = sh.getDataRange().getValues();
  if (vals.length <= 1) return {};

  var headers = vals[0];
  var dailyMap = {};

  for (var c = 3; c < headers.length; c++) {
    var rawH = headers[c];
    var dateStr = "";
    if (rawH instanceof Date) {
      dateStr = Utilities.formatDate(rawH, Session.getScriptTimeZone(), "yyyy-MM-dd");
    } else {
      var m = String(rawH || "").trim().match(/^(\d{4}-\d{2}-\d{2})/);
      dateStr = m ? m[1] : "";
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) continue;

    dailyMap[dateStr] = {};
    for (var i = 1; i < vals.length; i++) {
      var nisn = String(vals[i][1] || "-").trim();
      var nama = String(vals[i][2] || "").trim();
      var stRaw = String(vals[i][c] || "").trim().toUpperCase();
      if (nama && stRaw && stRaw !== "-") {
        var st = (stRaw === "LIBUR" || stRaw.indexOf("LIBUR") !== -1) ? "LBR" : stRaw;
        dailyMap[dateStr][nisn + "|" + nama] = st;
      }
    }
  }
  return dailyMap;
}

function writeKehadiranHarian(ss, dailyMap, siswaList, hariLiburMap) {
  var sh = ss.getSheetByName("Kehadiran_Harian");
  if (!sh) sh = ss.insertSheet("Kehadiran_Harian");
  sh.clear();

  var students = (Array.isArray(siswaList) && siswaList.length > 0) ? siswaList : readSiswa(ss);
  var liburObj = (hariLiburMap && typeof hariLiburMap === "object") ? hariLiburMap : readHariLibur(ss);

  var dateSet = {};
  Object.keys(dailyMap || {}).forEach(function(d) {
    if (dailyMap[d] && Object.keys(dailyMap[d]).length > 0) dateSet[d] = true;
  });
  Object.keys(liburObj || {}).forEach(function(hd) {
    if (/^\d{4}-\d{2}-\d{2}$/.test(hd)) dateSet[hd] = true;
  });
  var dates = Object.keys(dateSet).sort();

  var headers = ["No", "NISN", "Nama_Siswa"];
  var holidayColFlags = {};

  dates.forEach(function(d, dIdx) {
    if (liburObj && liburObj[d]) {
      var lbl = liburObj[d].reason || "LIBUR";
      headers.push(d + "\n[" + lbl + "]");
      holidayColFlags[dIdx] = true;
    } else {
      headers.push(d);
    }
  });
  headers = headers.concat(["Total_H", "Total_S", "Total_I", "Total_A", "Total_T", "Total_Libur"]);

  var rows = [headers];

  students.forEach(function(s, idx) {
    var key = (s.nisn || "-") + "|" + (s.nama || "");
    var row = [idx + 1, s.nisn || "-", s.nama || ""];
    var h = 0, sk = 0, iz = 0, al = 0, tl = 0, lbr = 0;

    dates.forEach(function(d, dIdx) {
      var isHol = Boolean(holidayColFlags[dIdx]);
      var stRaw = (dailyMap[d] && dailyMap[d][key]) ? String(dailyMap[d][key]).trim().toUpperCase() : "";
      if (isHol) {
        row.push("LIBUR");
        lbr++;
      } else if (!stRaw || stRaw === "-") {
        row.push("-");
      } else if (stRaw === "LBR" || stRaw === "LIBUR") {
        row.push("LIBUR");
        lbr++;
        holidayColFlags[dIdx] = true;
      } else {
        row.push(stRaw);
        if (stRaw === "H") h++;
        else if (stRaw === "S") sk++;
        else if (stRaw === "I") iz++;
        else if (stRaw === "A") al++;
        else if (stRaw === "T") { h++; tl++; }
      }
    });

    row.push(h, sk, iz, al, tl, lbr);
    rows.push(row);
  });

  sh.getRange(1, 1, rows.length, headers.length).setValues(rows);
  sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#c7d2fe").setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  if (rows.length > 1 && headers.length > 3) {
    sh.getRange(2, 4, rows.length - 1, headers.length - 3).setHorizontalAlignment("center").setVerticalAlignment("middle");
  }

  for (var cIdx = 0; cIdx < dates.length; cIdx++) {
    if (holidayColFlags[cIdx]) {
      var sheetCol = 4 + cIdx;
      sh.getRange(1, sheetCol, 1, 1)
        .setBackground("#dc2626")
        .setFontColor("#ffffff")
        .setFontWeight("bold");
      if (rows.length > 1) {
        sh.getRange(2, sheetCol, rows.length - 1, 1)
          .setBackground("#fee2e2")
          .setFontColor("#991b1b")
          .setFontWeight("bold");
      }
    }
  }
}

function readKehadiran(ss) {
  var sh = ss.getSheetByName("Rekap_Kehadiran");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[3]) continue;
    list.push({
      id: String(r[0] || ("kh_" + i)),
      bulan: String(r[1] || ""),
      nisn: String(r[2] || "-"),
      nama: String(r[3] || ""),
      hadir: Number(r[4] || 0),
      sakit: Number(r[5] || 0),
      izin: Number(r[6] || 0),
      alpa: Number(r[7] || 0),
      terlambat: Number(r[8] || 0),
      persen: String(r[9] || "100%"),
      catatan: String(r[10] || "-")
    });
  }
  return list;
}

function writeKehadiran(ss, list) {
  var sh = ss.getSheetByName("Rekap_Kehadiran");
  sh.clearContents();
  var rows = [["ID", "Bulan", "NISN", "Nama_Siswa", "Hadir", "Sakit", "Izin", "Alpa", "Terlambat", "Persentase_Hadir", "Catatan_Wali"]];
  list.forEach(function(k, idx) {
    rows.push([
      k.id || ("kh_" + (idx + 1)),
      k.bulan,
      k.nisn || "-",
      k.nama,
      Number(k.hadir || 0),
      Number(k.sakit || 0),
      Number(k.izin || 0),
      Number(k.alpa || 0),
      Number(k.terlambat || 0),
      k.persen || "100%",
      k.catatan || "-"
    ]);
  });
  sh.getRange(1, 1, rows.length, 11).setValues(rows);
  sh.getRange(1, 1, 1, 11).setFontWeight("bold").setBackground("#e0e7ff");
}

function readKasSiswa(ss) {
  var sh = ss.getSheetByName("Kas_Siswa_Mingguan");
  if (!sh) return [];
  var vals = sh.getDataRange().getValues();
  if (vals.length <= 1) return [];

  var headers = vals[0].map(function(h) { return String(h || "").trim(); });
  var list = [];
  var defaultBulan = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM");

  for (var i = 1; i < vals.length; i++) {
    var row = vals[i];
    var nisn = String(row[1] || "-").trim();
    var nama = String(row[2] || "").trim();
    if (!nama) continue;

    for (var c = 3; c < headers.length; c++) {
      var h = headers[c];
      if (!h.toLowerCase().startsWith("pekan")) continue;

      var cellVal = String(row[c] || "").trim();
      if (!cellVal || cellVal === "-" || cellVal === "0") continue;

      var pekanMatch = h.match(/Pekan\s*(\d+)/i);
      var pekanNum = pekanMatch ? Number(pekanMatch[1]) : (c - 2);
      var bulanMatch = h.match(/\(([^)]+)\)/);
      var bulanStr = bulanMatch ? bulanMatch[1].trim() : defaultBulan;

      var numMatch = cellVal.match(/(\d+)/);
      var nominal = numMatch ? Number(numMatch[1]) : 2000;
      var isWali = cellVal.toLowerCase().indexOf("wali") !== -1;

      list.push({
        id: "ksis_" + bulanStr + "_p" + pekanNum + "_" + nisn + "_" + i,
        tanggal: bulanStr + "-01",
        bulan: bulanStr,
        pekan: pekanNum,
        nisn: nisn,
        nama: nama,
        nominal: nominal,
        penagih: "Bendahara Kelas",
        statusSetor: isWali ? "Disetor Wali" : "Dipegang Bendahara"
      });
    }
  }
  return list;
}

function writeKasSiswa(ss, list, siswaList) {
  var sh = ss.getSheetByName("Kas_Siswa_Mingguan");
  if (!sh) sh = ss.insertSheet("Kas_Siswa_Mingguan");
  sh.clearContents();

  var students = (Array.isArray(siswaList) && siswaList.length > 0) ? siswaList : readSiswa(ss);
  var slotMap = {};
  (list || []).forEach(function(item) {
    var b = String(item.bulan || "").trim();
    var p = Number(item.pekan || 1);
    var key = b + "|" + p;
    if (!slotMap[key]) slotMap[key] = { bulan: b, pekan: p, key: key };
  });

  var slots = Object.keys(slotMap).map(function(k) { return slotMap[k]; });
  slots.sort(function(a, b) {
    if (a.bulan !== b.bulan) return a.bulan.localeCompare(b.bulan);
    return a.pekan - b.pekan;
  });

  if (slots.length === 0) {
    var curBulan = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM");
    for (var p = 1; p <= 4; p++) slots.push({ bulan: curBulan, pekan: p, key: curBulan + "|" + p });
  }

  var headers = ["No", "NISN", "Nama_Siswa"];
  slots.forEach(function(sl) { headers.push("Pekan " + sl.pekan + (sl.bulan ? " (" + sl.bulan + ")" : "")); });
  headers.push("Total_Bayar", "Sudah_Disetor_Wali", "Belum_Disetor_Bendahara");

  var rows = [headers];
  students.forEach(function(s, idx) {
    var row = [idx + 1, s.nisn || "-", s.nama || ""];
    var totalBayar = 0, totalWali = 0, totalBendahara = 0;

    slots.forEach(function(sl) {
      var found = null;
      for (var k = 0; k < (list || []).length; k++) {
        var it = list[k];
        if (String(it.bulan || "").trim() === sl.bulan && Number(it.pekan) === sl.pekan &&
            (String(it.nisn || "").trim() === String(s.nisn || "").trim() || String(it.nama || "").trim() === String(s.nama || "").trim())) {
          found = it;
          break;
        }
      }
      if (found) {
        var nom = Number(found.nominal || 2000);
        totalBayar += nom;
        if (found.statusSetor === "Disetor Wali") { totalWali += nom; row.push(nom + " (Wali)"); }
        else { totalBendahara += nom; row.push(nom + " (Bendahara)"); }
      } else {
        row.push("-");
      }
    });

    row.push(totalBayar, totalWali, totalBendahara);
    rows.push(row);
  });

  sh.getRange(1, 1, rows.length, headers.length).setValues(rows);
  sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#dcfce7").setHorizontalAlignment("center");
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  if (rows.length > 1) {
    sh.getRange(2, 4, rows.length - 1, slots.length).setHorizontalAlignment("center");
  }
}

function readKas(ss) {
  var sh = ss.getSheetByName("Kas_Kelas");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[4]) continue;
    var tgl = r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(r[1] || "");
    list.push({
      id: String(r[0] || ("kas_" + i)), tanggal: tgl, jenis: String(r[2] || "Masuk"), kategori: String(r[3] || "Iuran Kas"),
      keterangan: String(r[4] || ""), nominal: Number(r[5] || 0), saldo: Number(r[6] || 0)
    });
  }
  return list;
}

function writeKas(ss, list) {
  var sh = ss.getSheetByName("Kas_Kelas");
  sh.clearContents();
  var rows = [["ID_Transaksi", "Tanggal", "Jenis", "Kategori", "Keterangan", "Nominal", "Saldo_Berjalan"]];
  list.forEach(function(t, idx) {
    rows.push([t.id || ("kas_" + (idx + 1)), t.tanggal, t.jenis, t.kategori, t.keterangan, Number(t.nominal || 0), Number(t.saldo || 0)]);
  });
  sh.getRange(1, 1, rows.length, 7).setValues(rows);
  sh.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#ccfbf1");
}

function readInventaris(ss) {
  var sh = ss.getSheetByName("Inventaris_Kelas");
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[1]) continue;
    list.push({
      kode: String(r[0] || ("INV-" + i)), nama: String(r[1] || ""), jumlah: Number(r[2] || 1),
      kondisi: String(r[3] || "Baik"), keterangan: String(r[4] || "-")
    });
  }
  return list;
}

function writeInventaris(ss, list) {
  var sh = ss.getSheetByName("Inventaris_Kelas");
  sh.clearContents();
  var rows = [["Kode_Barang", "Nama_Barang", "Jumlah", "Kondisi", "Keterangan"]];
  list.forEach(function(inv, idx) {
    rows.push([inv.kode || ("INV-" + (idx + 1)), inv.nama, Number(inv.jumlah || 1), inv.kondisi, inv.keterangan || "-"]);
  });
  sh.getRange(1, 1, rows.length, 5).setValues(rows);
  sh.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#f3e8ff");
}
