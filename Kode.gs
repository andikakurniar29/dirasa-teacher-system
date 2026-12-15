/**
 * ============================================================================
 * FILE: Kode.gs (Google Apps Script — Terhubung ke Master_Siswa & Master_TP)
 * ============================================================================
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("DIRASA — Digital Integrated Record & Assessment System for Academics")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper aman untuk mengambil Spreadsheet aktif
 */
function getTargetSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("Spreadsheet tidak terdeteksi. Pastikan script ini dibuka dari menu Ekstensi > Apps Script di dalam file Google Sheets Anda.");
  }
  return ss;
}

/**
 * Jalankan fungsi ini 1x untuk memastikan header pada tab Absensi, Jurnal,
 * dan Nilai terformat rapi sesuai struktur aplikasi DIRASA.
 */
function setupDatabase() {
  const ss = getTargetSpreadsheet();

  const sheetAbsensi = getOrCreateSheet(ss, "Absensi");
  if (sheetAbsensi.getLastRow() === 0) {
    sheetAbsensi.appendRow(["Tanggal", "Sekolah", "Kelas", "NIS", "Nama_Siswa", "Status", "Catatan"]);
  }
  formatTableHeader(sheetAbsensi, 7);

  const sheetJurnal = getOrCreateSheet(ss, "Jurnal");
  if (sheetJurnal.getLastRow() === 0) {
    sheetJurnal.appendRow(["Tanggal", "Jam_Ke", "Sekolah", "Kelas", "Mata_Pelajaran", "Kode_TP", "Materi_Pokok", "Catatan_Refleksi"]);
  }
  formatTableHeader(sheetJurnal, 8);

  const sheetNilai = getOrCreateSheet(ss, "Nilai");
  if (sheetNilai.getLastRow() === 0) {
    sheetNilai.appendRow(["Sekolah", "Kelas", "Mata_Pelajaran", "NIS", "Nama_Siswa", "TP1", "TP2", "STS", "SAS", "Nilai_Akhir", "Keterangan", "Rincian_Komponen"]);
  }
  formatTableHeader(sheetNilai, 12);

  ensureJadwalSheet(ss);
  ensureAuthSheet(ss);
  return "Setup Database & Header berhasil dijalankan!";
}

/**
 * Memastikan tab Master_Jadwal tersedia dan berisi jadwal mengajar default
 */
function ensureJadwalSheet(ss) {
  let sheetJadwal = ss.getSheetByName("Master_Jadwal");
  if (!sheetJadwal) {
    sheetJadwal = ss.insertSheet("Master_Jadwal");
  }
  if (sheetJadwal.getLastRow() === 0) {
    sheetJadwal.appendRow(["Hari", "Jam_Ke", "Waktu", "Sekolah", "Kelas", "Mata_Pelajaran", "Keterangan"]);
    const defaultSchedules = [
      // SENIN
      ["Senin", "1", "07.45 - 09.45", "SMPN 1 Sukaresmi", "8.11", "Bahasa Inggris", "Sesi Pagi 1"],
      ["Senin", "2", "10.05 - 11.25", "SMPN 1 Sukaresmi", "7.3", "Bahasa Inggris", "Sesi Pagi 2"],
      ["Senin", "3", "13.00 - 14.10", "SMP IT Darussalam Al-Bisri", "9", "Bahasa Indonesia", "Sesi Siang 1"],
      ["Senin", "4", "14.10 - 15.20", "SMP IT Darussalam Al-Bisri", "8A", "Bahasa Arab", "Sesi Siang 2"],
      // SELASA
      ["Selasa", "1", "07.45 - 09.45", "SMPN 1 Sukaresmi", "8.10", "Bahasa Inggris", "Sesi Pagi 1"],
      ["Selasa", "2", "10.05 - 11.25", "SMPN 1 Sukaresmi", "7.2", "Bahasa Inggris", "Sesi Pagi 2"],
      ["Selasa", "3", "13.00 - 14.10", "SMP IT Darussalam Al-Bisri", "8A", "Bahasa Indonesia", "Sesi Siang 1"],
      ["Selasa", "4", "14.10 - 15.20", "SMP IT Darussalam Al-Bisri", "8B", "Bahasa Arab", "Sesi Siang 2"],
      // RABU
      ["Rabu", "1", "07.45 - 08.25", "SMPN 1 Sukaresmi", "7.2", "Bahasa Inggris", "Sesi Pagi 1"],
      ["Rabu", "2", "09.05 - 09.45", "SMPN 1 Sukaresmi", "8.9", "Bahasa Inggris", "Sesi Pagi 2"],
      ["Rabu", "3", "10.05 - 11.25", "SMPN 1 Sukaresmi", "8.9", "Bahasa Inggris", "Sesi Pagi 3"],
      ["Rabu", "4", "13.00 - 14.10", "SMP IT Darussalam Al-Bisri", "8A", "Bahasa Indonesia", "Sesi Siang 1"],
      ["Rabu", "5", "14.10 - 15.20", "SMP IT Darussalam Al-Bisri", "8B", "Bahasa Indonesia", "Sesi Siang 2"],
      // KAMIS
      ["Kamis", "1", "14.10 - 15.20", "SMP IT Darussalam Al-Bisri", "8B", "Bahasa Indonesia", "Sesi Siang"],
      ["Kamis", "2", "15.40 - 16.50", "SMP IT Darussalam Al-Bisri", "9", "Bahasa Indonesia", "Sesi Sore"],
      // JUMAT
      ["Jumat", "1", "07.30 - 08.10", "SMPN 1 Sukaresmi", "7.3", "Bahasa Inggris", "Sesi Pagi 1"],
      ["Jumat", "2", "08.10 - 08.50", "SMPN 1 Sukaresmi", "7.1", "Bahasa Inggris", "Sesi Pagi 2"],
      ["Jumat", "3", "09.15 - 10.35", "SMPN 1 Sukaresmi", "7.1", "Bahasa Inggris", "Sesi Pagi 3"],
      // SABTU
      ["Sabtu", "1", "07.00 - 08.10", "SMA Plus Adda'wah", "12 IPS", "Sejarah", "Sesi Pagi 1"],
      ["Sabtu", "2", "09.50 - 11.10", "SMA Plus Adda'wah", "12 IPA", "Sejarah", "Sesi Pagi 2"]
    ];
    sheetJadwal.getRange(2, 1, defaultSchedules.length, 7).setValues(defaultSchedules);
  }
  formatTableHeader(sheetJadwal, 7);
  return sheetJadwal;
}

/**
 * Memastikan tab akun pengguna (Users_Auth) tersedia untuk autentikasi login guru
 */
function ensureAuthSheet(ss) {
  let sheetAuth = ss.getSheetByName("Users_Auth");
  if (!sheetAuth) {
    sheetAuth = ss.insertSheet("Users_Auth");
  }
  if (sheetAuth.getLastRow() <= 1) {
    if (sheetAuth.getLastRow() === 0) {
      sheetAuth.appendRow(["Username", "Password", "Nama_Lengkap", "NIP", "Role", "Status"]);
    }
    sheetAuth.appendRow(["andika", "dirasa2026", "Andika Kurnia Rachman, S.Pd., M.Pd.", "", "Guru Utama", "AKTIF"]);
    formatTableHeader(sheetAuth, 6);
  }
  return sheetAuth;
}

/**
 * Helper pembersih karakter tak terlihat (zero-width space / NBSP) pada kredensial
 */
function cleanCredentialString(val) {
  return String(val === null || val === undefined ? "" : val)
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, "")
    .trim();
}

/**
 * Verifikasi Username & Password pada tab Users_Auth di Google Sheets
 */
function verifyLogin(username, password) {
  const inputUser = cleanCredentialString(username).toLowerCase();
  const inputPass = cleanCredentialString(password);

  if (!inputUser || !inputPass) {
    return { success: false, message: "Username dan Password wajib diisi." };
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const sheetAuth = ensureAuthSheet(ss);
      const rows = sheetAuth.getDataRange().getDisplayValues();

      for (let i = 1; i < rows.length; i++) {
        const rUser   = cleanCredentialString(rows[i][0]).toLowerCase();
        const rPass   = cleanCredentialString(rows[i][1]);
        const rNama   = cleanCredentialString(rows[i][2]) || "Andika Kurnia Rachman, S.Pd., M.Pd.";
        const rNip    = cleanCredentialString(rows[i][3]);
        const rRole   = cleanCredentialString(rows[i][4]) || "Pendidik";
        const rStatus = cleanCredentialString(rows[i][5] || "AKTIF").toUpperCase();

        if (!rUser) continue;

        if (rUser === inputUser && rPass === inputPass) {
          if (rStatus && rStatus !== "AKTIF" && rStatus !== "ACTIVE") {
            return { success: false, message: "Akun Anda berstatus NONAKTIF. Hubungi administrator." };
          }
          return {
            success: true,
            message: "Login berhasil! Memuat ruang kerja DIRASA...",
            user: {
              rowNum: i + 1,
              username: cleanCredentialString(rows[i][0]),
              nama: rNama,
              nip: rNip,
              role: rRole
            }
          };
        }
      }
    }
  } catch (err) {
    // Lanjut ke pengecekan kredensial bawaan jika akses sheet belum diotorisasi
  }

  // Fallback kredensial guru utama agar tidak pernah tertahan di gerbang login
  if (inputUser === "andika" && inputPass === "dirasa2026") {
    return {
      success: true,
      message: "Login berhasil! Memuat ruang kerja DIRASA...",
      user: {
        rowNum: 2,
        username: "andika",
        nama: "Andika Kurnia Rachman, S.Pd., M.Pd.",
        nip: "",
        role: "Guru Utama"
      }
    };
  }

  return { success: false, message: "Username atau Password tidak sesuai dengan data di tab Users_Auth." };
}

/**
 * Memperbarui Username atau Password akun guru di tab Users_Auth
 */
function updateAccountCredentials(currentUsername, oldPassword, newUsername, newPassword) {
  const ss = getTargetSpreadsheet();
  const sheetAuth = ensureAuthSheet(ss);
  const rows = sheetAuth.getDataRange().getDisplayValues();

  const curU = String(currentUsername || "").trim().toLowerCase();
  const oldP = String(oldPassword || "").trim();
  const newU = String(newUsername || "").trim();
  const newP = String(newPassword || "").trim();

  if (!newU || !newP) {
    throw new Error("Username baru dan Password baru tidak boleh kosong.");
  }

  for (let i = 1; i < rows.length; i++) {
    const rUser = String(rows[i][0] || "").trim().toLowerCase();
    const rPass = String(rows[i][1] || "").trim();
    if (rUser === curU) {
      if (rPass !== oldP) {
        throw new Error("Password lama yang Anda masukkan salah.");
      }
      sheetAuth.getRange(i + 1, 1, 1, 2).setValues([[newU, newP]]);
      return "Username & Password akun berhasil diperbarui di Google Sheets!";
    }
  }

  throw new Error("Akun pengguna tidak ditemukan.");
}

/**
 * Helper: Mencari baris header tabel yang sebenarnya
 */
function findHeaderRowIndex(rows, mustMatchKeywords) {
  for (let i = 0; i < Math.min(6, rows.length); i++) {
    const rowLower = rows[i].map(c => String(c).toLowerCase().trim());
    const joined = rowLower.join(" ");
    if (joined.includes("primary key:") || joined.includes("foreign key:")) continue;
    const hitCount = mustMatchKeywords.filter(kw => rowLower.some(cell => cell.includes(kw))).length;
    if (hitCount >= 2) return i;
  }
  return 0;
}

/**
 * Mengambil seluruh data dari tab Master_Siswa, Master_TP, Master_CP, Master_Mapel,
 * Master_Materi, Absensi, Jurnal, dan Nilai.
 */
function getAllData() {
  try {
    const ss = getTargetSpreadsheet();

    const schoolMatchers = [
      { keywords: ["darussalam", "albisri", "al-bisri", "smpit"], label: "SMP IT Darussalam Al-Bisri" },
      { keywords: ["sukaresmi", "smpn1", "smpn 1"], label: "SMPN 1 Sukaresmi" },
      { keywords: ["addawah", "adda'wah", "sma"], label: "SMA Plus Adda'wah" }
    ];

    function normalizeSchoolName(rawText) {
      const clean = String(rawText || "").toLowerCase().replace(/[^a-z0-9]/g, "");
      const found = schoolMatchers.find(m => m.keywords.some(kw => clean.includes(kw.replace(/[^a-z0-9]/g, ""))));
      return found ? found.label : String(rawText || "").trim();
    }

    function isMetadataRow(rowArr) {
      const joined = rowArr.join(" ").toLowerCase();
      return joined.includes("primary key:") || joined.includes("foreign key:") || joined.trim() === "";
    }

    // 0. PETAKAN RELASI Master_Mapel & Master_CP
    const mapelMap = {};
    const masterMapelList = [];
    const canonicalMapelNames = {};
    const sheetMapel = ss.getSheetByName("Master_Mapel");
    if (sheetMapel) {
      const rawM = sheetMapel.getDataRange().getDisplayValues();
      if (rawM.length > 1) {
        const hIdx = findHeaderRowIndex(rawM, ["mapel", "kode", "sekolah", "nama"]);
        const h = rawM[hIdx].map(c => String(c).toLowerCase().trim());
        const iKode = h.findIndex(c => c.includes("kode"));
        const iNama = h.findIndex(c => c.includes("nama") || (c.includes("mapel") && !c.includes("kode")));
        const iSek  = h.findIndex(c => c.includes("sekolah") || c.includes("unit") || c.includes("jenjang"));
        const iKls  = h.findIndex(c => c.includes("kelas") || c.includes("fase") || c.includes("tingkat"));
        rawM.slice(hIdx + 1).forEach(r => {
          if (isMetadataRow(r)) return;
          const kd = iKode !== -1 ? String(r[iKode]).trim() : "";
          const nm = iNama !== -1 ? String(r[iNama]).trim() : (r[1] ? String(r[1]).trim() : kd);
          const sk = iSek !== -1 ? normalizeSchoolName(r[iSek]) : "";
          const kl = iKls !== -1 ? String(r[iKls]).trim() : "";
          if (nm) {
            canonicalMapelNames[nm.toLowerCase()] = nm;
          }
          if (kd) {
            mapelMap[kd] = { nama: nm || kd, sekolah: sk, kelas: kl };
          }
          if (nm) {
            masterMapelList.push({ kode: kd, nama: nm, sekolah: sk, kelas: kl });
          }
        });
      }
    }

    function resolveCanonicalMapel(rawVal) {
      const clean = String(rawVal || "").trim();
      if (!clean) return "";
      if (mapelMap[clean]) return mapelMap[clean].nama;
      const lower = clean.toLowerCase();
      if (canonicalMapelNames[lower]) return canonicalMapelNames[lower];
      return clean.replace(/\w\S*/g, w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
    }

    const cpMap = {};
    const sheetCP = ss.getSheetByName("Master_CP");
    if (sheetCP) {
      const rawCP = sheetCP.getDataRange().getDisplayValues();
      if (rawCP.length > 1) {
        const hIdx = findHeaderRowIndex(rawCP, ["cp", "kode", "fase", "elemen"]);
        const h = rawCP[hIdx].map(c => String(c).toLowerCase().trim());
        const iKode  = h.findIndex(c => c.includes("kode_cp") || c === "kode");
        const iMapel = h.findIndex(c => c.includes("mapel"));
        const iSek   = h.findIndex(c => c.includes("sekolah") || c.includes("unit") || c.includes("jenjang"));
        const iFase  = h.findIndex(c => c.includes("fase") || c.includes("kelas"));
        const iMat   = h.findIndex(c => c.includes("materi") || c.includes("elemen") || c.includes("lingkup") || c.includes("topik"));
        rawCP.slice(hIdx + 1).forEach(r => {
          if (isMetadataRow(r)) return;
          const kd = iKode !== -1 ? String(r[iKode]).trim() : "";
          const rawMapel = iMapel !== -1 ? String(r[iMapel]).trim() : "";
          const relMapel = mapelMap[rawMapel];
          if (kd) {
            cpMap[kd] = {
              mapel: resolveCanonicalMapel(relMapel ? relMapel.nama : rawMapel),
              sekolah: (iSek !== -1 && r[iSek]) ? normalizeSchoolName(r[iSek]) : (relMapel ? relMapel.sekolah : ""),
              fase: iFase !== -1 ? String(r[iFase]).trim() : (relMapel ? relMapel.kelas : ""),
              materi: iMat !== -1 ? String(r[iMat]).trim() : ""
            };
          }
        });
      }
    }

    // 0b. BACA TAB Master_Materi JIKA TERSEDIA
    const masterMateriList = [];
    const sheetMateri = ss.getSheetByName("Master_Materi") || ss.getSheetByName("Materi");
    if (sheetMateri) {
      const rawMat = sheetMateri.getDataRange().getDisplayValues();
      if (rawMat.length > 1) {
        const hIdx = findHeaderRowIndex(rawMat, ["materi", "mapel", "tp", "topik", "sekolah"]);
        const h = rawMat[hIdx].map(c => String(c).toLowerCase().trim());
        const iSek  = h.findIndex(c => c.includes("sekolah") || c.includes("unit"));
        const iKls  = h.findIndex(c => c.includes("kelas") || c.includes("fase"));
        const iMap  = h.findIndex(c => c.includes("mapel") || c.includes("pelajaran"));
        const iTp   = h.findIndex(c => c.includes("tp"));
        const iMat  = h.findIndex(c => c.includes("materi") || c.includes("topik") || c.includes("pokok") || c.includes("bab"));
        rawMat.slice(hIdx + 1).forEach(r => {
          if (isMetadataRow(r)) return;
          const matText = iMat !== -1 ? String(r[iMat]).trim() : "";
          if (!matText) return;
          const rawMap = iMap !== -1 ? String(r[iMap]).trim() : "";
          masterMateriList.push({
            sekolah: iSek !== -1 ? normalizeSchoolName(r[iSek]) : "",
            kelas: iKls !== -1 ? String(r[iKls]).trim() : "",
            mapel: resolveCanonicalMapel(rawMap),
            kodeTp: iTp !== -1 ? String(r[iTp]).trim() : "",
            materi: matText
          });
        });
      }
    }

    // 1. BACA TAB Master_Siswa
    let allStudents = [];
    const sheetSiswa = ss.getSheetByName("Master_Siswa");
    if (sheetSiswa) {
      const rawSiswa = sheetSiswa.getDataRange().getDisplayValues();
      if (rawSiswa.length > 1) {
        const hIdx = findHeaderRowIndex(rawSiswa, ["nama", "kelas", "sekolah", "nis"]);
        const h = rawSiswa[hIdx].map(col => String(col).toLowerCase().trim());
        const iSekolah = h.findIndex(col => col.includes("sekolah") || col.includes("unit"));
        const iKelas   = h.findIndex(col => col.includes("kelas") || col.includes("rombel"));
        const iNis     = h.findIndex(col => !col.includes("kelamin") && (col === "nis" || col === "nisn" || col.includes("nomor induk") || col.includes("no_induk")));
        const iNama    = h.findIndex(col => col.includes("nama"));
        const iLp      = h.findIndex(col => col === "l/p" || col === "lp" || col.includes("kelamin") || col === "jk" || col === "gender");

        rawSiswa.slice(hIdx + 1).forEach((r, idx) => {
          if (isMetadataRow(r)) return;
          const nama = iNama !== -1 ? String(r[iNama] || "").trim() : "";
          if (!nama || nama.toLowerCase() === "nama_siswa" || nama.toLowerCase() === "nama siswa") return;

          const sekolah = iSekolah !== -1 ? normalizeSchoolName(r[iSekolah]) : "Umum";
          const kelas   = iKelas !== -1 ? String(r[iKelas] || "-").trim() : "-";
          const rawNis  = iNis !== -1 ? String(r[iNis] || "").trim() : "";
          const nis     = (rawNis === "-" || rawNis.toUpperCase() === "L" || rawNis.toUpperCase() === "P") ? "" : rawNis;
          const lp      = iLp !== -1 ? String(r[iLp] || "-").trim() : "-";
          const sheetRowNum = hIdx + 2 + idx;

          allStudents.push([
            "SISWA_" + sheetRowNum,
            sekolah,
            kelas,
            nis,
            nama,
            lp,
            sheetRowNum
          ]);
        });
      }
    }

    // 2. BACA TAB Master_TP
    let tpRows = [];
    const sheetTP = ss.getSheetByName("Master_TP") || ss.getSheetByName("TP");
    if (sheetTP) {
      const rawTP = sheetTP.getDataRange().getDisplayValues();
      if (rawTP.length > 1) {
        const hIdx  = findHeaderRowIndex(rawTP, ["kode", "tp", "deskripsi", "tujuan", "materi"]);
        const h     = rawTP[hIdx].map(col => String(col).toLowerCase().trim());
        const iKode = h.findIndex(col => col.includes("kode_tp") || col === "kode" || col === "tp");
        const iCp   = h.findIndex(col => col.includes("kode_cp"));
        const iSek  = h.findIndex(col => col.includes("sekolah") || col.includes("unit") || col.includes("jenjang"));
        const iMap  = h.findIndex(col => col.includes("mapel") || col.includes("pelajaran"));
        const iFase = h.findIndex(col => col.includes("fase") || col.includes("kelas"));
        const iDesk = h.findIndex(col => col.includes("deskripsi") || col.includes("tujuan") || col.includes("rumusan"));
        const iKktp = h.findIndex(col => col.includes("kktp") || col.includes("kkm"));
        const iMat  = h.findIndex(col => col.includes("materi") || col.includes("lingkup") || col.includes("topik") || col.includes("bab"));

        rawTP.slice(hIdx + 1).forEach((r, idx) => {
          if (isMetadataRow(r)) return;
          const kode = iKode !== -1 ? String(r[iKode] || "").trim() : (r[0] || "TP." + (idx + 1));
          if (!kode || kode.toLowerCase() === "kode_tp") return;

          const kdCp   = iCp !== -1 ? String(r[iCp] || "").trim() : "";
          const relCP  = cpMap[kdCp] || {};

          const rawSekCandidate = iSek !== -1 ? String(r[iSek] || "").trim() : "";
          const isActuallyMateri = /^bab\b|^materi\b|^topik\b/i.test(rawSekCandidate);
          const normSek = (!isActuallyMateri && rawSekCandidate) ? normalizeSchoolName(rawSekCandidate) : "";
          const isKnownSchool = schoolMatchers.some(m => m.label === normSek);

          let sekolah = isKnownSchool ? normSek : (relCP.sekolah || "");

          const rawMap  = iMap !== -1 ? String(r[iMap] || "").trim() : "";
          const relMapelObj = mapelMap[rawMap] || Object.values(mapelMap).find(m => m.nama.toLowerCase() === rawMap.toLowerCase());
          let mapel     = resolveCanonicalMapel((relMapelObj?.nama || rawMap) || relCP.mapel || "");

          if (!sekolah && relMapelObj?.sekolah) {
            sekolah = relMapelObj.sekolah;
          }

          if (!mapel) {
            const refCode = (kode + " " + kdCp).toUpperCase();
            const matchedMapelKey = Object.keys(mapelMap).find(k => k && refCode.includes(k.toUpperCase()));
            if (matchedMapelKey) {
              mapel = resolveCanonicalMapel(mapelMap[matchedMapelKey].nama);
              if (!sekolah) sekolah = mapelMap[matchedMapelKey].sekolah;
            } else if (refCode.includes("BIN") || refCode.includes("IND")) {
              mapel = resolveCanonicalMapel("Bahasa Indonesia");
            } else if (refCode.includes("INF") || refCode.includes("TIK")) {
              mapel = resolveCanonicalMapel("Informatika");
            } else if (refCode.includes("PAI") || refCode.includes("PABP")) {
              mapel = resolveCanonicalMapel("Pendidikan Agama Islam");
            } else if (refCode.includes("BAR") || refCode.includes("ARB")) {
              mapel = resolveCanonicalMapel("Bahasa Arab");
            } else if (refCode.includes("MTK") || refCode.includes("MAT")) {
              mapel = resolveCanonicalMapel("Matematika");
            } else if (refCode.includes("IPA")) {
              mapel = resolveCanonicalMapel("IPA");
            } else if (refCode.includes("IPS")) {
              mapel = resolveCanonicalMapel("IPS");
            } else if (refCode.includes("BING") || refCode.includes("ENG")) {
              mapel = resolveCanonicalMapel("Bahasa Inggris");
            } else if (refCode.includes("SEJ")) {
              mapel = resolveCanonicalMapel("Sejarah");
            } else if (refCode.includes("PKN") || refCode.includes("PPKN")) {
              mapel = resolveCanonicalMapel("Pendidikan Pancasila");
            } else {
              mapel = "Umum";
            }
          }

          const fase = (iFase !== -1 && r[iFase]) ? String(r[iFase]).trim() : (relCP.fase || "-");

          if (!sekolah) {
            const fUp = fase.toUpperCase();
            if (/\b(10|11|12|X|XI|XII|FASE E|FASE F)\b/.test(fUp)) {
              sekolah = "SMA Plus Adda'wah";
            } else if (/\b(7|8|9|VII|VIII|IX|FASE D)\b/.test(fUp)) {
              sekolah = "SMP IT Darussalam Al-Bisri";
            }
          }

          const deskripsi = iDesk !== -1 ? String(r[iDesk] || "").trim() : "-";
          const kktp      = iKktp !== -1 ? (String(r[iKktp] || "").trim() || "75") : "75";
          const materi    = (iMat !== -1 && r[iMat])
            ? String(r[iMat]).trim()
            : (isActuallyMateri ? rawSekCandidate : (relCP.materi || ""));
          const sheetRowNum = hIdx + 2 + idx;

          tpRows.push([kode, sekolah, mapel, fase, deskripsi, kktp, materi, sheetRowNum]);
        });
      }
    }

    // 3. BACA TAB Master_Jadwal
    const sheetJadwal = ensureJadwalSheet(ss);
    const rawJadwal = sheetJadwal.getDataRange().getDisplayValues();
    const jadwalRows = [];
    if (rawJadwal.length > 1) {
      rawJadwal.slice(1).forEach((r, idx) => {
        if (isMetadataRow(r) || !r[0]) return;
        jadwalRows.push([
          String(r[0] || "").trim(),
          String(r[1] || "").trim(),
          String(r[2] || "").trim(),
          normalizeSchoolName(r[3]),
          String(r[4] || "").trim(),
          resolveCanonicalMapel(r[5]),
          String(r[6] || "").trim(),
          idx + 2
        ]);
      });
    }

    // 4. BACA TAB Absensi (sertakan sheetRowNum di indeks ke-7 untuk Edit & Hapus)
    const sheetAbsensi = ss.getSheetByName("Absensi");
    const absensiRows = [];
    if (sheetAbsensi) {
      const rawA = sheetAbsensi.getDataRange().getDisplayValues();
      if (rawA.length > 1) {
        rawA.slice(1).forEach((r, idx) => {
          if (isMetadataRow(r)) return;
          absensiRows.push([
            r[0] || "",
            r[1] || "",
            r[2] || "",
            r[3] || "",
            r[4] || "",
            r[5] || "",
            r[6] || "",
            idx + 2 // sheetRowNum
          ]);
        });
      }
    }

    // 5. BACA TAB Jurnal (sertakan sheetRowNum di indeks ke-8 untuk fitur Edit & Hapus)
    const sheetJurnal = ss.getSheetByName("Jurnal");
    const jurnalRows = [];
    if (sheetJurnal) {
      const rawJ = sheetJurnal.getDataRange().getDisplayValues();
      if (rawJ.length > 1) {
        rawJ.slice(1).forEach((r, idx) => {
          if (isMetadataRow(r)) return;
          jurnalRows.push([
            r[0] || "",
            r[1] || "",
            r[2] || "",
            r[3] || "",
            r[4] || "",
            r[5] || "",
            r[6] || "",
            r[7] || "",
            idx + 2 // sheetRowNum
          ]);
        });
      }
    }

    return {
      siswa: allStudents,
      tp: tpRows,
      mapelMaster: masterMapelList,
      materiMaster: masterMateriList,
      jadwal: jadwalRows,
      absensi: absensiRows,
      jurnal: jurnalRows,
      nilai: getSheetData(ss, "Nilai")
    };
  } catch (err) {
    throw new Error("Gagal membaca data Sheets: " + err.message);
  }
}

function simpanJadwalBaru(row) {
  const ss = getTargetSpreadsheet();
  const sheet = ensureJadwalSheet(ss);
  sheet.appendRow(row);
  return "Jadwal mengajar baru berhasil ditambahkan ke Master_Jadwal!";
}

function hapusJadwalRow(rowNum) {
  const ss = getTargetSpreadsheet();
  const sheet = ensureJadwalSheet(ss);
  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris jadwal tidak valid.");
  }
  sheet.deleteRow(targetRow);
  return "Jadwal mengajar berhasil dihapus.";
}

function getSheetData(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const values = sheet.getDataRange().getDisplayValues();
  return values.length > 1 ? values.slice(1) : [];
}

function simpanAbsensi(rows) {
  const sheet = getTargetSpreadsheet().getSheetByName("Absensi");
  if (rows && rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
  return "Absensi berhasil disimpan ke Google Sheets!";
}

/**
 * Memperbarui 1 baris riwayat presensi siswa pada tab Absensi
 */
function updateAbsensiRow(rowNum, rowValues) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Absensi");
  if (!sheet) throw new Error("Tab Absensi tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris presensi tidak valid atau sudah dihapus.");
  }

  sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  return "Riwayat presensi siswa berhasil diperbarui!";
}

/**
 * Menghapus 1 baris riwayat presensi siswa dari tab Absensi
 */
function hapusAbsensiRow(rowNum) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Absensi");
  if (!sheet) throw new Error("Tab Absensi tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris presensi tidak valid atau sudah dihapus.");
  }

  sheet.deleteRow(targetRow);
  return "Riwayat presensi siswa berhasil dihapus.";
}

/**
 * Menambah siswa baru atau memperbarui data siswa yang sudah ada pada tab Master_Siswa
 */
function simpanAtauUpdateSiswa(data) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Master_Siswa");
  if (!sheet) throw new Error("Tab Master_Siswa tidak ditemukan di spreadsheet.");

  const raw = sheet.getDataRange().getDisplayValues();
  const hIdx = raw.length > 0 ? findHeaderRowIndex(raw, ["nama", "kelas", "sekolah", "nis"]) : 0;
  const headers = raw.length > 0
    ? raw[hIdx].map(col => String(col).toLowerCase().trim())
    : ["sekolah", "kelas", "nis", "nama_siswa", "l/p"];

  const colCount = Math.max(headers.length, 5);
  const targetRow = data.rowNum ? Number(data.rowNum) : (sheet.getLastRow() + 1);
  const existingRow = (data.rowNum && targetRow <= sheet.getLastRow())
    ? sheet.getRange(targetRow, 1, 1, colCount).getValues()[0]
    : new Array(colCount).fill("");

  headers.forEach((col, i) => {
    if (col === "no" || col === "no_urut" || col === "id") {
      if (!data.rowNum) existingRow[i] = Math.max(1, targetRow - hIdx - 1);
    } else if (col.includes("sekolah") || col.includes("unit")) {
      existingRow[i] = data.sekolah;
    } else if (col.includes("kelas") || col.includes("rombel")) {
      existingRow[i] = data.kelas;
    } else if (!col.includes("kelamin") && (col === "nis" || col === "nisn" || col.includes("nomor induk") || col.includes("no_induk"))) {
      existingRow[i] = data.nis || "";
    } else if (col.includes("nama")) {
      existingRow[i] = data.nama;
    } else if (col === "l/p" || col === "lp" || col.includes("kelamin") || col === "jk" || col === "gender") {
      existingRow[i] = data.lp;
    }
  });

  sheet.getRange(targetRow, 1, 1, colCount).setValues([existingRow]);
  return data.rowNum
    ? `Data siswa "${data.nama}" berhasil diperbarui!`
    : `Siswa baru "${data.nama}" berhasil ditambahkan ke Master_Siswa!`;
}

/**
 * Menghapus baris siswa keluar/mutasi dari tab Master_Siswa berdasarkan nomor baris Sheets
 */
function hapusSiswa(rowNum, expectedName) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Master_Siswa");
  if (!sheet) throw new Error("Tab Master_Siswa tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris siswa tidak valid atau sudah dihapus.");
  }

  const rowText = sheet.getRange(targetRow, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].join(" ").toLowerCase();
  if (expectedName && !rowText.includes(String(expectedName).toLowerCase().trim())) {
    throw new Error("Urutan baris di Sheets telah berubah. Silakan klik Refresh terlebih dahulu.");
  }

  sheet.deleteRow(targetRow);
  return `Data siswa "${expectedName}" berhasil dihapus dari Master_Siswa.`;
}

function simpanJurnal(row) {
  const sheet = getTargetSpreadsheet().getSheetByName("Jurnal");
  sheet.appendRow(row);
  return "Jurnal mengajar berhasil disimpan!";
}

/**
 * Memperbarui baris jurnal mengajar yang sudah tersimpan di tab Jurnal
 */
function updateJurnalRow(rowNum, rowValues) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Jurnal");
  if (!sheet) throw new Error("Tab Jurnal tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris jurnal tidak valid atau sudah dihapus.");
  }

  sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  return "Riwayat jurnal mengajar berhasil diperbarui!";
}

/**
 * Menghapus baris jurnal mengajar dari tab Jurnal
 */
function hapusJurnalRow(rowNum) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Jurnal");
  if (!sheet) throw new Error("Tab Jurnal tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris jurnal tidak valid atau sudah dihapus.");
  }

  sheet.deleteRow(targetRow);
  return "Riwayat jurnal mengajar berhasil dihapus.";
}

function simpanTP(row) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Master_TP") || ss.getSheetByName("TP");
  if (!sheet) return "Tab Master_TP tidak ditemukan.";

  const raw = sheet.getDataRange().getDisplayValues();
  const hIdx = raw.length > 0 ? findHeaderRowIndex(raw, ["kode", "tp", "deskripsi", "tujuan", "materi"]) : 0;
  const headers = raw.length > 0
    ? raw[hIdx].map(col => String(col).toLowerCase().trim())
    : ["kode_tp", "sekolah", "mata_pelajaran", "fase_kelas", "deskripsi_tp", "kktp", "materi_pokok"];

  const newRow = new Array(headers.length).fill("");
  headers.forEach((col, i) => {
    if (col.includes("kode") || col === "tp") newRow[i] = row[0];
    else if (col.includes("sekolah") || col.includes("unit") || col.includes("jenjang")) newRow[i] = row[1];
    else if (col.includes("mapel") || col.includes("pelajaran")) newRow[i] = row[2];
    else if (col.includes("fase") || col.includes("kelas")) newRow[i] = row[3];
    else if (col.includes("deskripsi") || col.includes("tujuan") || col.includes("rumusan")) newRow[i] = row[4];
    else if (col.includes("kktp") || col.includes("kkm")) newRow[i] = row[5];
    else if (col.includes("materi") || col.includes("lingkup") || col.includes("topik")) newRow[i] = row[6] || "";
  });

  const hasMapped = newRow.some(v => v !== "");
  sheet.appendRow(hasMapped ? newRow : row);
  return "Tujuan Pembelajaran (TP) berhasil ditambahkan ke Master_TP!";
}

/**
 * Memperbarui 1 baris data TP pada tab Master_TP berdasarkan nomor baris Google Sheets
 */
function updateMasterTPRow(rowNum, data) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Master_TP") || ss.getSheetByName("TP");
  if (!sheet) throw new Error("Tab Master_TP tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris TP tidak valid atau sudah dihapus.");
  }

  const raw = sheet.getDataRange().getDisplayValues();
  const hIdx = findHeaderRowIndex(raw, ["kode", "tp", "deskripsi", "tujuan", "materi"]);
  const headers = raw[hIdx].map(col => String(col).toLowerCase().trim());
  const colCount = Math.max(headers.length, 6);
  const existingRow = sheet.getRange(targetRow, 1, 1, colCount).getValues()[0];

  headers.forEach((col, i) => {
    if (col.includes("kode_tp") || col === "kode" || col === "tp") existingRow[i] = data.kode;
    else if (col.includes("sekolah") || col.includes("unit") || col.includes("jenjang")) existingRow[i] = data.sekolah;
    else if (col.includes("mapel") || col.includes("pelajaran")) existingRow[i] = data.mapel;
    else if (col.includes("fase") || col.includes("kelas")) existingRow[i] = data.fase;
    else if (col.includes("deskripsi") || col.includes("tujuan") || col.includes("rumusan")) existingRow[i] = data.deskripsi;
    else if (col.includes("kktp") || col.includes("kkm")) existingRow[i] = data.kktp;
    else if (col.includes("materi") || col.includes("lingkup") || col.includes("topik") || col.includes("bab")) existingRow[i] = data.materi;
  });

  sheet.getRange(targetRow, 1, 1, colCount).setValues([existingRow]);
  return `Tujuan Pembelajaran "${data.kode}" berhasil diperbarui di Master_TP!`;
}

/**
 * Menghapus 1 baris data TP dari tab Master_TP berdasarkan nomor baris Google Sheets
 */
function hapusMasterTPRow(rowNum, expectedKode) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName("Master_TP") || ss.getSheetByName("TP");
  if (!sheet) throw new Error("Tab Master_TP tidak ditemukan.");

  const targetRow = Number(rowNum);
  if (!targetRow || targetRow < 2 || targetRow > sheet.getLastRow()) {
    throw new Error("Baris TP tidak valid atau sudah dihapus.");
  }

  sheet.deleteRow(targetRow);
  return `Tujuan Pembelajaran "${expectedKode || ''}" berhasil dihapus dari Master_TP.`;
}

function simpanNilai(rows) {
  const sheet = getTargetSpreadsheet().getSheetByName("Nilai");
  if (rows && rows.length > 0) {
    if (sheet.getLastColumn() < 12 && sheet.getLastRow() >= 1) {
      sheet.getRange(1, 12).setValue("Rincian_Komponen");
    }
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
  return "Daftar nilai berhasil disimpan!";
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function formatTableHeader(sheet, colCount) {
  const range = sheet.getRange(1, 1, 1, colCount);
  range.setBackground("#101B2D");
  range.setFontColor("#C6A66B");
  range.setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, colCount);
}

/**
 * Menyimpan Gemini API Key dengan aman di ScriptProperties Google Apps Script
 */
function saveGeminiApiKey(apiKey) {
  const cleanKey = String(apiKey || "").trim();
  if (!cleanKey) {
    throw new Error("API Key Gemini tidak boleh kosong.");
  }
  PropertiesService.getScriptProperties().setProperty("GEMINI_API_KEY", cleanKey);
  return "Gemini API Key berhasil disimpan dengan aman di server Apps Script!";
}

/**
 * Mengecek apakah Gemini API Key sudah dikonfigurasi di server
 */
function getGeminiApiKeyStatus() {
  const key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY") || "";
  return {
    configured: key.length > 10,
    masked: key.length > 10 ? (key.slice(0, 6) + "••••••••" + key.slice(-4)) : ""
  };
}

/**
 * Endpoint Server-Side untuk Generate ATP, Modul Ajar, & Bahan Ajar via Gemini API
 * Menghindari masalah CORS / API Key kosong pada Google Apps Script Web App
 */
function generatePerangkatAjarAI(params) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) {
    throw new Error("Gemini API Key belum diatur. Silakan masukkan API Key Gemini Anda pada menu Pengaturan > Integrasi Gemini AI terlebih dahulu.");
  }

  const docType = params.docType || "ATP";
  const sekolah = params.sekolah || "-";
  const kelas = params.kelas || "-";
  const mapel = params.mapel || "-";
  const tpMateri = params.tpMateri || "-";
  const alokasi = params.alokasi || "-";
  const model = params.model || "Deep Learning";
  const extra = params.extra || "";
  const teacherName = params.teacherName || "Andika Kurnia Rachman, S.Pd., M.Pd.";
  const tahunAjaran = params.tahunAjaran || "2026/2027";
  const semester = params.semester || "Ganjil";

  const docTypeNames = {
    ATP: "Alur Tujuan Pembelajaran (ATP)",
    MODUL_AJAR: "Modul Ajar Kurikulum Merdeka",
    BAHAN_AJAR: "Bahan Ajar & Lembar Kerja Peserta Didik (LKPD)"
  };

  const systemInstruction = "Anda adalah pakar kurikulum dan pengembang perangkat pembelajaran Kurikulum Merdeka di Indonesia. Susunlah dokumen administrasi guru secara profesional, sistematis, siap cetak, dan menggunakan Bahasa Indonesia baku yang komunikatif. Gunakan format Markdown terstruktur (heading, tabel Markdown yang rapi, daftar poin, dan penekanan tebal).";

  let strukturWajib = "";
  if (docType === "ATP") {
    strukturWajib = "1. Identitas Alur Tujuan Pembelajaran (ATP) & Rasional Mata Pelajaran\n2. Capaian Pembelajaran (CP) Elemen Terkait\n3. Tabel Alur Tujuan Pembelajaran (ATP) terurut logis (kolom: No, Kode TP, Rumusan Tujuan Pembelajaran, Lingkup Materi/Materi Pokok, Alokasi JP, Dimensi Profil Lulusan, dan Asesmen)\n4. Pemetaan Distribusi Semester Ganjil & Genap";
  } else if (docType === "MODUL_AJAR") {
    strukturWajib = "1. Informasi Umum (Identitas Sekolah, Penyusun, Kelas/Fase, Alokasi Waktu, Kompetensi Awal, Dimensi Profil Lulusan, Sarana Prasarana, Target Peserta Didik, Model Pembelajaran)\n2. Komponen Inti (Tujuan Pembelajaran, Pemahaman Bermakna, Pertanyaan Pemantik)\n3. Langkah-Langkah Kegiatan Pembelajaran (Pendahuluan, Kegiatan Inti sesuai model " + model + ", dan Penutup)\n4. Asesmen Pembelajaran (Asesmen Diagnostik, Formatif, Sumatif beserta Rubrik Penilaian)\n5. Pengayaan, Remedial, serta Refleksi Guru & Peserta Didik";
  } else {
    strukturWajib = "1. Identitas Bahan Ajar & Tujuan Pembelajaran\n2. Peta Konsep & Apersepsi Kontekstual\n3. Uraian Materi Pokok Mendalam (sistematis, komunikatif, dilengkapi contoh nyata)\n4. Rangkuman Materi & Glosarium Istilah Penting\n5. Lembar Kerja Peserta Didik (LKPD) & Latihan Soal Evaluasi beserta Kunci Jawaban & Pedoman Penskoran";
  }

  const userPrompt = "Buatkan dokumen **" + (docTypeNames[docType] || docType) + "** yang lengkap dan siap digunakan dengan identitas berikut:\n" +
    "- Satuan Pendidikan: " + sekolah + "\n" +
    "- Mata Pelajaran: " + mapel + "\n" +
    "- Kelas / Rombel: " + kelas + "\n" +
    "- Tahun Ajaran / Semester: " + tahunAjaran + " / Semester " + semester + "\n" +
    "- Nama Penyusun (Guru): " + teacherName + "\n" +
    "- Alokasi Waktu: " + alokasi + "\n" +
    "- Model / Pendekatan Pembelajaran: " + model + "\n\n" +
    "Data Tujuan Pembelajaran (TP) & Lingkup Materi:\n" + tpMateri + "\n\n" +
    (extra ? "Permintaan Khusus Guru: " + extra + "\n\n" : "") +
    "Struktur wajib yang harus dimuat:\n" + strukturWajib;

  const url = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3-flash-preview:generateContent?key=" + encodeURIComponent(apiKey);
  const payload = {
    contents: [{ parts: [{ text: userPrompt }] }],
    systemInstruction: {
      parts: [{ text: systemInstruction }]
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const json = JSON.parse(response.getContentText() || "{}");
  if (code !== 200) {
    const errMsg = (json.error && json.error.message) ? json.error.message : ("HTTP Error " + code);
    throw new Error("Gemini API Error: " + errMsg);
  }

  const generatedText = json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts && json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text;
  if (!generatedText) {
    throw new Error("Respons dari Gemini AI kosong. Silakan coba lagi.");
  }

  return generatedText;
}
