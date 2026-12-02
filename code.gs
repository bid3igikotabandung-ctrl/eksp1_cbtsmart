// Konfigurasi Spreadsheet
const SPREADSHEET_ID = '1cKCgZPk7twCw3zLMMGGrB0zAAhv_cFytHiNVmO7CcxE'
const SHEET_NAME = 'Sheet1';
const TOTAL_SOAL_PG = 40;
const TOTAL_SOAL_ESSAY = 5;
const TOTAL_KESELURUHAN = TOTAL_SOAL_PG + TOTAL_SOAL_ESSAY;
const WAKTU_UJIAN = 90; // menit

// Kunci Jawaban (Tanpa Bobot - Hanya 40 Soal Pilihan Ganda)
const KUNCI_JAWABAN = {
    1: 'C', 2: 'A', 3: 'B', 4: 'E', 5: 'D', 6: 'B', 7: 'D', 8: 'A', 9: 'E', 10: 'B',
    11: 'A', 12: 'B', 13: 'B', 14: 'B', 15: 'A', 16: 'C', 17: 'D', 18: 'E', 19: 'A', 20: 'C',
    21: 'C', 22: 'D', 23: 'A', 24: 'E', 25: 'C', 26: 'D', 27: 'A', 28: 'A', 29: 'A', 30: 'C',
    31: 'E', 32: 'D', 33: 'B', 34: 'B', 35: 'C', 36: 'C', 37: 'B', 38: 'C', 39: 'A', 40: 'D'
};

// Konfigurasi Database Siswa
const SHEET_DATABASE_SISWA = 'DatabaseSiswa';

// Konfigurasi Database Mapel
const SHEET_DATABASE_MAPEL = 'DatabaseMapel';

// Konfigurasi Database Pengaturan
const SHEET_DATABASE_PENGATURAN = 'DatabasePengaturan';

function initDatabasePengaturan() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_DATABASE_PENGATURAN);
    if (!sheet) {
        sheet = ss.insertSheet(SHEET_DATABASE_PENGATURAN);
        sheet.appendRow(['Setting Name', 'Setting Value']);
        sheet.appendRow(['logoUrl', 'https://blogger.googleusercontent.com/img/b/R29vZ2xl/AVvXsEga8iu5_hzK50eqht7MuQC8lykKThY1txnVRFbjt5_S0FhUiMSf-FuO0cATQ70ZbgSZfdd92D0wk33qCop3PZApN0JGtw3nM0emKBcwBS5RqepTutY7Z4Rnauo7tF8lBHJaoYOc4jY4nndoWHg25vHU78Zt0lQ8aDTJDm2tUOagTXe9QmdvryS9Od3noMg/s320/Logo%20SMAPI%20Remaker%20Vertikal.png']);
        sheet.appendRow(['appTitle', 'CBT Smart SMAPi 2026']);
        sheet.appendRow(['appSubtitle', 'Sistem Manajemen Asesmen Rapi dan Tertib -SMAPI 2026']);
        sheet.appendRow(['backgroundUrl', 'https://blogger.googleusercontent.com/img/a/AVvXsEgmyhATmYDQshO2YPAsHEcu9vHxl8pIFCA-NGzCA5GzVMN73nqooSlVlGcd3ngh6tBO3vlhBhvFBRVMHhnXRqfi6FWlpu2MA6Gq9mvCMpIUtw7GXNnSiWScrmGOz0mnmLhzdHqWnn4sxqUCmh7WgzlyBe5224bAjl9s_sDN5Z9e2W74Wr40oosrqS-oYHfA=w640-h358']);
        sheet.appendRow(['schoolName', 'Nama Sekolah Anda']);
        sheet.appendRow(['principalName', 'Nama Kepala Sekolah']);
        sheet.appendRow(['schoolAddress', 'Alamat Lengkap Sekolah']);
        sheet.appendRow(['signatureUrl', '']);
    }
    return sheet;
}

function clearBootstrapCache() {
    try {
        CacheService.getScriptCache().removeAll(['cbt_pengaturan_v1', 'cbt_login_bootstrap_v1']);
    } catch (e) {}
}

function getPengaturan() {
    try {
        const cache = CacheService.getScriptCache();
        const cached = cache.get('cbt_pengaturan_v1');
        if (cached) {
            try {
                return { success: true, data: JSON.parse(cached) };
            } catch (e) {}
        }
        const sheet = initDatabasePengaturan();
        const data = sheet.getDataRange().getValues();
        let settings = {};
        for (let i = 1; i < data.length; i++) {
            const key = (data[i][0] || '').toString().trim();
            if (!key) continue;
            settings[key] = data[i][1] !== undefined && data[i][1] !== null ? data[i][1].toString() : '';
        }
        try {
            cache.put('cbt_pengaturan_v1', JSON.stringify(settings), 120);
        } catch (e) {}
        return { success: true, data: settings };
    } catch (e) {
        Logger.log(`Error getPengaturan: ${e.toString()}`);
        return { success: false, message: 'Gagal mengambil data pengaturan: ' + e.toString() };
    }
}

function savePengaturan(settingsData) {
    try {
        const sheet = initDatabasePengaturan();
        const data = sheet.getDataRange().getValues();
        
        // Update existing or add new
        for (const key in settingsData) {
            let found = false;
            for (let i = 1; i < data.length; i++) {
                if (data[i][0] === key) {
                    sheet.getRange(i + 1, 2).setValue(settingsData[key]);
                    found = true;
                    break;
                }
            }
            if (!found) {
                sheet.appendRow([key, settingsData[key]]);
            }
        }
        clearBootstrapCache();
        return { success: true, message: 'Pengaturan berhasil disimpan!' };
    } catch (e) {
        return { success: false, message: 'Error menyimpan pengaturan: ' + e.toString() };
    }
}

function doGet(e) {
    if (e && e.parameter && e.parameter.action) {
        const action = (e.parameter.action || '').toString().trim();
        if (action === 'ping') {
            return createJsonResponse({ ok: true, status: 'ready', service: 'cbt-smart-gas-api' }, e.parameter.callback);
        }
        if (action === 'rpc') {
            const fnName = (e.parameter.fn || '').toString().trim();
            let args = [];
            try {
                args = e.parameter.args ? JSON.parse(e.parameter.args) : [];
                if (!Array.isArray(args)) args = [args];
            } catch (parseErr) {
                return createJsonResponse({ ok: false, error: 'Parameter args tidak valid: ' + parseErr.toString() }, e.parameter.callback);
            }
            return createJsonResponse(executeRpcCall(fnName, args), e.parameter.callback);
        }
    }

    const template = HtmlService.createTemplateFromFile('index');
    
    // Ambil pengaturan & data bootstrap login secara sinkron (dengan CacheService agar super cepat)
    let settings = {};
    let bootstrap = { success: false };
    try {
        const settingsResponse = getPengaturan();
        if (settingsResponse && settingsResponse.success && settingsResponse.data) {
            settings = settingsResponse.data;
        }
    } catch(e) {
        Logger.log(`Error doGet settings: ${e.toString()}`);
    }
    try {
        const bootRes = getLoginBootstrapData();
        if (bootRes && bootRes.success) {
            bootstrap = bootRes;
        }
    } catch(e) {
        Logger.log(`Error doGet bootstrap: ${e.toString()}`);
    }
    const safeJson = (obj) => JSON.stringify(obj)
        .replace(/</g, '\\u003c')
        .replace(/>/g, '\\u003e')
        .replace(/&/g, '\\u0026')
        .replace(/\u2028/g, '\\u2028')
        .replace(/\u2029/g, '\\u2029');

    template.initialSettings = settings;
    template.initialSettingsJson = safeJson(settings);
    template.initialBootstrapJson = safeJson(bootstrap);
    
    const pageTitle = settings.appTitle ? settings.appTitle + ' - Ujian Online' : 'CBT Smart SMAPi 2026 - Ujian Online';

    return template
        .evaluate()
        .setTitle(pageTitle)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function initDatabaseSiswa(ssOverride) {
    const ss = ssOverride || SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_DATABASE_SISWA);
    if (!sheet) {
        sheet = ss.insertSheet(SHEET_DATABASE_SISWA);
        sheet.appendRow(['Kelas', 'Nama Siswa', 'Password', 'Link Foto', 'Menu', 'Ruang', 'Sesi']);
    } else {
        let lastCol = Math.max(1, sheet.getLastColumn());
        let header = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
        if (header.indexOf('Link Foto') === -1) {
            lastCol++;
            sheet.getRange(1, lastCol).setValue('Link Foto');
        }
        if (header.indexOf('Menu') === -1) {
            lastCol++;
            sheet.getRange(1, lastCol).setValue('Menu');
        }
        if (header.indexOf('Ruang') === -1) {
            lastCol++;
            sheet.getRange(1, lastCol).setValue('Ruang');
        }
        if (header.indexOf('Sesi') === -1) {
            lastCol++;
            sheet.getRange(1, lastCol).setValue('Sesi');
        }
    }
    return sheet;
}

function getDatabaseSiswa(ssOverride) {
    try {
        const sheet = initDatabaseSiswa(ssOverride);
        const data = sheet.getDataRange().getDisplayValues();
        const dataSiswa = {};
        
        // Skip header
        for (let i = 1; i < data.length; i++) {
            const kelas = (data[i][0] || '').toString().trim();
            const nama = (data[i][1] || '').toString().trim();
            
            if (!kelas || !nama) continue;
            
            if (!dataSiswa[kelas]) {
                dataSiswa[kelas] = [];
            }
            dataSiswa[kelas].push(nama);
        }
        
        return { success: true, data: dataSiswa };
    } catch (e) {
        Logger.log(`Error getDatabaseSiswa: ${e.toString()}`);
        return { success: false, message: 'Gagal mengambil data siswa dari database: ' + e.toString() };
    }
}

function getLoginBootstrapData() {
    try {
        const cache = CacheService.getScriptCache();
        const cached = cache.get('cbt_login_bootstrap_v1');
        if (cached) {
            try {
                const parsed = JSON.parse(cached);
                if (parsed && parsed.success) return parsed;
            } catch (e) {}
        }

        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const siswaSheet = ss.getSheetByName(SHEET_DATABASE_SISWA) || initDatabaseSiswa(ss);
        const siswaRaw = siswaSheet.getDataRange().getValues();
        const dataSiswa = {};
        for (let i = 1; i < siswaRaw.length; i++) {
            const kelas = (siswaRaw[i][0] || '').toString().trim();
            const nama = (siswaRaw[i][1] || '').toString().trim();
            if (!kelas || !nama) continue;
            if (!dataSiswa[kelas]) dataSiswa[kelas] = [];
            dataSiswa[kelas].push(nama);
        }

        const guruSheet = ss.getSheetByName(SHEET_DATABASE_GURU) || initDatabaseGuru(ss);
        const guruRaw = guruSheet.getDataRange().getValues();
        const gurus = [];
        for (let i = 1; i < guruRaw.length; i++) {
            const username = (guruRaw[i][0] || '').toString().trim();
            if (!username) continue;
            gurus.push({
                username: username,
                mataPelajaran: (guruRaw[i][1] || '').toString().trim()
            });
        }

        const res = {
            success: true,
            siswa: dataSiswa,
            gurus: gurus
        };
        try {
            cache.put('cbt_login_bootstrap_v1', JSON.stringify(res), 120);
        } catch (e) {}
        return res;
    } catch (e) {
        Logger.log(`Error getLoginBootstrapData: ${e.toString()}`);
        return {
            success: false,
            message: 'Gagal terhubung ke database Spreadsheet: ' + e.toString()
        };
    }
}

function initDatabaseMapel() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_DATABASE_MAPEL);
    if (!sheet) {
        sheet = ss.insertSheet(SHEET_DATABASE_MAPEL);
        sheet.appendRow(['Mata Pelajaran', 'Kelas', 'Token', 'Link PDF', 'Sheet Tujuan', 'Kunci Jawaban', 'Status', 'Jumlah PG', 'Jumlah Essay', 'Waktu Ujian', 'Opsi PG', 'Konfigurasi Soal', 'Tipe Penilaian', 'Menu Ujian', 'Kalkulator', 'Tipe Tampilan', 'Acak Soal', 'Tampilkan Nilai', 'Kunci Selesai', 'Mode Kamera']);
    } else {
        let header = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
        if (header.indexOf('Status') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Status');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Jumlah Soal') === -1 && header.indexOf('Jumlah PG') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Jumlah Soal');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Jumlah Essay') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Jumlah Essay');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Waktu Ujian') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Waktu Ujian');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Opsi PG') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Opsi PG');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Konfigurasi Soal') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Konfigurasi Soal');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Tipe Penilaian') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Tipe Penilaian');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Menu Ujian') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Menu Ujian');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Kalkulator') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Kalkulator');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Tipe Tampilan') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Tipe Tampilan');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Acak Soal') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Acak Soal');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Tampilkan Nilai') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Tampilkan Nilai');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Kunci Selesai') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Kunci Selesai');
        }
        header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (header.indexOf('Mode Kamera') === -1) {
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Mode Kamera');
        }
    }
    return sheet;
}

function normalizeModeKamera(val) {
    if (val === undefined || val === null || val === '') return 'Nonaktif';
    const v = val.toString().trim().toLowerCase();
    if (v === 'wajib' || v === 'ya' || v === 'required') return 'Wajib';
    if (v === 'opsional' || v === 'optional') return 'Opsional';
    return 'Nonaktif';
}

function normalizeKunciSelesaiMinutes(val) {
    if (val === undefined || val === null || val === '') return 0;
    const parsed = parseInt(val, 10);
    if (isNaN(parsed) || parsed <= 0) return 0;
    return Math.min(30, parsed);
}

function getDatabaseMapel(userKelas, isAdmin = false, userMenu = '') {
    try {
        const sheet = initDatabaseMapel();
        const dataRange = sheet.getDataRange();
        const data = dataRange.getDisplayValues();
        const rawData = dataRange.getValues();
        const mapels = [];
        const header = (data[0] || []).map(h => (h || '').toString().trim());
        const statusIdx = header.indexOf('Status');
        const pgIdx = header.indexOf('Jumlah Soal') !== -1 ? header.indexOf('Jumlah Soal') : header.indexOf('Jumlah PG');
        const essayIdx = header.indexOf('Jumlah Essay');
        const waktuIdx = header.indexOf('Waktu Ujian');
        const opsiIdx = header.indexOf('Opsi PG');
        const configIdx = header.indexOf('Konfigurasi Soal');
        const tipeIdx = header.indexOf('Tipe Penilaian');
        const menuIdx = header.indexOf('Menu Ujian');
        const calcIdx = header.indexOf('Kalkulator');
        const tampilanIdx = header.indexOf('Tipe Tampilan');
        const acakIdx = header.indexOf('Acak Soal');
        const showScoreIdx = header.indexOf('Tampilkan Nilai');
        const kunciSelesaiIdx = header.indexOf('Kunci Selesai');
        const modeKameraIdx = header.indexOf('Mode Kamera');
        
        for (let i = 1; i < data.length; i++) {
            const namaMapel = (data[i][0] || '').toString().trim();
            const kelasMapel = (data[i][1] || '').toString().trim();
            const token = (data[i][2] || '').toString().trim();
            const pdfUrl = (data[i][3] || '').toString().trim();
            const sheetTujuan = (data[i][4] || '').toString().trim();
            const kunci = (data[i][5] || '').toString().trim();
            const statusVal = statusIdx !== -1 ? (data[i][statusIdx] || '').toString().trim() : '';
            const status = statusVal !== '' ? statusVal : 'Nonaktif';
            
            const jmlPG = pgIdx !== -1 && rawData[i][pgIdx] !== '' ? (parseInt(rawData[i][pgIdx], 10) || TOTAL_SOAL_PG) : TOTAL_SOAL_PG;
            const jmlEssay = essayIdx !== -1 && rawData[i][essayIdx] !== '' ? (parseInt(rawData[i][essayIdx], 10) || 0) : TOTAL_SOAL_ESSAY;
            const waktuUjian = waktuIdx !== -1 && rawData[i][waktuIdx] !== '' ? (parseInt(rawData[i][waktuIdx], 10) || WAKTU_UJIAN) : WAKTU_UJIAN;
            const opsiPG = opsiIdx !== -1 && rawData[i][opsiIdx] !== '' ? (parseInt(rawData[i][opsiIdx], 10) || 5) : 5;
            const konfigurasiSoal = configIdx !== -1 ? (data[i][configIdx] || '').toString() : '';
            const tipePenilaian = tipeIdx !== -1 ? (data[i][tipeIdx] || '').toString() : '';
            const menuUjian = menuIdx !== -1 && data[i][menuIdx] ? data[i][menuIdx].toString().trim() : '';
            const kalkulator = calcIdx !== -1 && data[i][calcIdx] ? data[i][calcIdx].toString().trim() : 'Tidak';
            const tipeTampilan = tampilanIdx !== -1 && data[i][tampilanIdx] ? data[i][tampilanIdx].toString().trim() : 'PDF Embed';
            const acakSoal = acakIdx !== -1 && data[i][acakIdx] ? data[i][acakIdx].toString().trim() : 'Ya';
            const tampilkanNilai = showScoreIdx !== -1 && data[i][showScoreIdx] ? data[i][showScoreIdx].toString().trim() : 'Ya';
            const kunciSelesai = kunciSelesaiIdx !== -1 ? normalizeKunciSelesaiMinutes(rawData[i][kunciSelesaiIdx]) : 0;
            const modeKamera = modeKameraIdx !== -1 ? normalizeModeKamera(data[i][modeKameraIdx]) : 'Nonaktif';
            
            if (namaMapel) {
                // Filter status untuk siswa
                if (!isAdmin && status.toString().trim().toLowerCase() === 'nonaktif') {
                    continue;
                }

                // Filter kelas
                const uk = (userKelas || '').toString().trim();
                const km = (kelasMapel || '').toString().trim();

                let isClassMatch = false;
                if (!uk || !km || km.toLowerCase() === 'semua' || uk === km) {
                    isClassMatch = true;
                } else {
                    const kmArr = km.split(',').map(k => k.trim()).filter(k => k !== '');
                    for (let k of kmArr) {
                        if (uk.toLowerCase() === k.toLowerCase()) {
                            isClassMatch = true;
                            break;
                        }
                        try {
                            // Menggunakan word boundary (\b) agar 'X' tidak cocok dengan 'XII'
                            const regex = new RegExp('\\b' + k + '\\b', 'i');
                            if (regex.test(uk)) {
                                isClassMatch = true;
                                break;
                            }
                        } catch(e) {
                            if (uk.toLowerCase().includes(k.toLowerCase())) {
                                isClassMatch = true;
                                break;
                            }
                        }
                    }
                }

                // Filter menu
                let isMenuMatch = true;
                if (!isAdmin && menuUjian) {
                    const menuArr = menuUjian.split(',').map(m => m.trim().toUpperCase()).filter(m => m !== '');
                    if (menuArr.length > 0) {
                        const um = (userMenu || '').toString().trim().toUpperCase();
                        if (!menuArr.includes(um)) {
                            isMenuMatch = false;
                        }
                    }
                }

                if (isAdmin || (isClassMatch && isMenuMatch)) {
                    mapels.push({
                        id: i + 1, // Menyimpan row index (1-based spreadsheet index)
                        nama: namaMapel,
                        kelas: kelasMapel,
                        token: token,
                        pdfUrl: pdfUrl,
                        sheetTujuan: sheetTujuan,
                        kunciJawaban: kunci,
                        status: status || 'Nonaktif',
                        jumlahPG: jmlPG,
                        jumlahEssay: jmlEssay,
                        waktuUjian: waktuUjian,
                        opsiPG: opsiPG,
                        konfigurasiSoal: konfigurasiSoal,
                        tipePenilaian: tipePenilaian,
                        menu: menuUjian,
                        kalkulator: kalkulator,
                        tipeTampilan: tipeTampilan,
                        acakSoal: acakSoal,
                        tampilkanNilai: tampilkanNilai,
                        kunciSelesai: kunciSelesai,
                        modeKamera: modeKamera
                    });
                }
            }
        }
        
        return { success: true, data: mapels };
    } catch (e) {
        Logger.log(`Error getDatabaseMapel: ${e.toString()}`);
        return { success: false, message: 'Gagal mengambil data mata pelajaran' };
    }
}

function parseQuestionNumberSet(inputStr) {
    const set = new Set();
    if (!inputStr) return set;
    const parts = inputStr.toString().split(/[,;\s]+/).map(s => s.trim()).filter(Boolean);
    parts.forEach(part => {
        const rangeMatch = part.match(/^(\d+)\s*[-–—−]\s*(\d+)$/);
        if (rangeMatch) {
            const start = parseInt(rangeMatch[1], 10);
            const end = parseInt(rangeMatch[2], 10);
            if (!isNaN(start) && !isNaN(end) && start <= end) {
                for (let n = start; n <= end; n++) set.add(n);
            }
        } else {
            const num = parseInt(part, 10);
            if (!isNaN(num) && num > 0) set.add(num);
        }
    });
    return set;
}

function evaluateQuestionAnswer(tipeSoalRaw, kunciRaw, jawabanRaw, isBonus) {
    const tipeSoal = (tipeSoalRaw || 'PG').toString().trim().toUpperCase();
    const isEmpty = !jawabanRaw || jawabanRaw === null || jawabanRaw === '' || jawabanRaw === '-' ||
        (typeof jawabanRaw === 'string' && jawabanRaw.replace(/_/g, '').replace(/-/g, '').trim() === '');

    if (isBonus) {
        return { points: 1, benarUtuh: 1, salah: 0, kosong: 0, isCorrect: true, isEmpty: false };
    }
    if (isEmpty) {
        return { points: 0, benarUtuh: 0, salah: 0, kosong: 1, isCorrect: false, isEmpty: true };
    }
    if (!kunciRaw) {
        return { points: 0, benarUtuh: 0, salah: 1, kosong: 0, isCorrect: false, isEmpty: false };
    }

    const k = kunciRaw.toString().toUpperCase().replace(/\s/g, '');
    const j = jawabanRaw.toString().toUpperCase().replace(/\s/g, '').replace(/_/g, '');

    if (tipeSoal.startsWith('BS') || tipeSoal.startsWith('MJD')) {
        const kSeq = tipeSoal.startsWith('BS') ? k.replace(/[^BS]/g, '') : k.replace(/[^A-O]/g, '');
        const numStatements = kSeq.length;
        if (numStatements > 0) {
            let poinParsial = 0;
            for (let st = 0; st < numStatements; st++) {
                if (j[st] && j[st] === kSeq[st]) poinParsial++;
            }
            const poinSoalIni = poinParsial / numStatements;
            return {
                points: poinSoalIni,
                benarUtuh: poinSoalIni === 1 ? 1 : 0,
                salah: poinSoalIni === 1 ? 0 : 1,
                kosong: 0,
                isCorrect: poinSoalIni === 1,
                isEmpty: false
            };
        }
        return { points: 0, benarUtuh: 0, salah: 1, kosong: 0, isCorrect: false, isEmpty: false };
    }

    if (tipeSoal.startsWith('PGM')) {
        const uniqueK = [...new Set(k.replace(/[^A-O]/g, '').split(''))];
        const numCorrect = uniqueK.length;
        if (numCorrect > 0) {
            let correctSelected = 0;
            let wrongSelected = 0;
            const uniqueJ = [...new Set(j.replace(/[^A-O]/g, '').split(''))];
            for (let i = 0; i < uniqueJ.length; i++) {
                if (uniqueK.includes(uniqueJ[i])) correctSelected++;
                else wrongSelected++;
            }
            let poinSoalIni = (correctSelected - wrongSelected) / numCorrect;
            if (poinSoalIni < 0) poinSoalIni = 0;
            const sortedK = uniqueK.slice().sort().join('');
            const sortedJ = uniqueJ.slice().sort().join('');
            const exact = sortedJ === sortedK;
            return {
                points: poinSoalIni,
                benarUtuh: exact ? 1 : 0,
                salah: exact ? 0 : 1,
                kosong: 0,
                isCorrect: exact,
                isEmpty: false
            };
        }
        return { points: 0, benarUtuh: 0, salah: 1, kosong: 0, isCorrect: false, isEmpty: false };
    }

    if (tipeSoal === 'IS' || tipeSoal === 'ISIAN') {
        const jClean = j.replace(/[^A-Z0-9]/g, '');
        const altKeys = k.split('|').map(x => x.replace(/[^A-Z0-9]/g, ''));
        const ok = jClean !== '' && altKeys.includes(jClean);
        return {
            points: ok ? 1 : 0,
            benarUtuh: ok ? 1 : 0,
            salah: ok ? 0 : 1,
            kosong: 0,
            isCorrect: ok,
            isEmpty: false
        };
    }

    // PG standar
    const jRawTrim = jawabanRaw.toString().trim().toUpperCase();
    const kRawTrim = kunciRaw.toString().trim().toUpperCase();
    const ok = (j === k) || jRawTrim.startsWith(kRawTrim + '.') || jRawTrim.startsWith(kRawTrim + ' ') || jRawTrim.startsWith(kRawTrim + ')');
    return {
        points: ok ? 1 : 0,
        benarUtuh: ok ? 1 : 0,
        salah: ok ? 0 : 1,
        kosong: 0,
        isCorrect: ok,
        isEmpty: false
    };
}

function resolveMapelGradingSpec(mapelNama, mapelKelas, sheetTujuanOverride, overrides) {
    const ov = overrides || {};
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetMapel = initDatabaseMapel();
    const dataRange = sheetMapel.getDataRange();
    const disp = dataRange.getDisplayValues();
    const raw = dataRange.getValues();
    const header = (disp[0] || []).map(h => (h || '').toString().trim());

    const pgIdx = header.indexOf('Jumlah Soal') !== -1 ? header.indexOf('Jumlah Soal') : header.indexOf('Jumlah PG');
    const essayIdx = header.indexOf('Jumlah Essay');
    const configIdx = header.indexOf('Konfigurasi Soal');
    const tampilanIdx = header.indexOf('Tipe Tampilan');
    const penilaianIdx = header.indexOf('Tipe Penilaian');
    const sheetIdx = header.indexOf('Sheet Tujuan');
    const kunciIdx = header.indexOf('Kunci Jawaban');

    let matchedRow = null;
    const targetSheet = (sheetTujuanOverride || '').toString().trim().toLowerCase();
    const targetNama = (mapelNama || '').toString().trim().toLowerCase();
    const targetKelas = (mapelKelas || '').toString().trim().toLowerCase();

    for (let i = 1; i < disp.length; i++) {
        const mn = (disp[i][0] || '').toString().trim().toLowerCase();
        const mk = (disp[i][1] || '').toString().trim().toLowerCase();
        const ms = (sheetIdx !== -1 && disp[i][sheetIdx] ? disp[i][sheetIdx] : '').toString().trim().toLowerCase();
        if (targetSheet && ms && ms === targetSheet) {
            matchedRow = i;
            break;
        }
        if (targetNama && mn === targetNama && (!targetKelas || mk === targetKelas)) {
            matchedRow = i;
            break;
        }
    }

    let totalPG = ov.jumlahPG !== undefined && ov.jumlahPG !== null && ov.jumlahPG !== ''
        ? parseInt(ov.jumlahPG, 10)
        : (matchedRow !== null && pgIdx !== -1 && raw[matchedRow][pgIdx] !== '' ? parseInt(raw[matchedRow][pgIdx], 10) : TOTAL_SOAL_PG);
    if (isNaN(totalPG) || totalPG < 0) totalPG = TOTAL_SOAL_PG;

    let totalEssay = ov.jumlahEssay !== undefined && ov.jumlahEssay !== null && ov.jumlahEssay !== ''
        ? parseInt(ov.jumlahEssay, 10)
        : (matchedRow !== null && essayIdx !== -1 && raw[matchedRow][essayIdx] !== '' ? parseInt(raw[matchedRow][essayIdx], 10) : 0);
    if (isNaN(totalEssay) || totalEssay < 0) totalEssay = 0;

    const konfigurasiSoal = ov.konfigurasiSoal !== undefined
        ? (ov.konfigurasiSoal || '').toString()
        : (matchedRow !== null && configIdx !== -1 ? (disp[matchedRow][configIdx] || '').toString() : '');
    const tipeTampilan = matchedRow !== null && tampilanIdx !== -1 && disp[matchedRow][tampilanIdx]
        ? disp[matchedRow][tampilanIdx].toString().trim()
        : 'PDF Embed';
    const tipePenilaian = matchedRow !== null && penilaianIdx !== -1 && disp[matchedRow][penilaianIdx]
        ? disp[matchedRow][penilaianIdx].toString().trim()
        : 'Terpisah';
    const kunciStr = ov.kunciJawaban !== undefined
        ? (ov.kunciJawaban || '').toString()
        : (matchedRow !== null && kunciIdx !== -1 ? (disp[matchedRow][kunciIdx] || '').toString().trim() : '');
    const sheetTujuan = sheetTujuanOverride || (matchedRow !== null && sheetIdx !== -1 && disp[matchedRow][sheetIdx]
        ? disp[matchedRow][sheetIdx].toString().trim()
        : `Hasil_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100));

    const configMap = parseKonfigurasiSoalMap(konfigurasiSoal);
    const hasConfig = konfigurasiSoal.trim() !== '';
    const activeKeys = {};
    const activeTypes = {};
    let soalSheetKeysFound = false;

    if (tipeTampilan === 'Soal Satuan' && mapelNama && mapelKelas && !(ov.kunciJawaban && ov.kunciJawaban.replace(/,/g, '').trim() !== '')) {
        const soalSheet = ss.getSheetByName(`Soal_${mapelNama}_${mapelKelas}`);
        if (soalSheet) {
            const soalData = soalSheet.getDataRange().getValues();
            const headers = soalData[0] || [];
            const tipeColIdx = headers.indexOf('Tipe');
            const kunciColIdx = headers.indexOf('Kunci Jawaban');
            if (kunciColIdx !== -1) {
                soalSheetKeysFound = true;
                for (let r = 1; r < soalData.length; r++) {
                    const noSoal = parseInt(soalData[r][0], 10);
                    if (isNaN(noSoal) || noSoal <= 0) continue;
                    const sheetTipe = tipeColIdx !== -1 && soalData[r][tipeColIdx] ? soalData[r][tipeColIdx].toString().trim().toUpperCase() : '';
                    const tipeSoal = configMap[noSoal] || sheetTipe || (hasConfig ? 'PG' : (noSoal > totalPG ? 'ESSAY' : 'PG'));
                    activeTypes[noSoal] = tipeSoal;
                    if (tipeSoal !== 'ESSAY' && tipeSoal !== 'ES') {
                        activeKeys[noSoal] = (soalData[r][kunciColIdx] || '').toString().trim().toUpperCase();
                    }
                }
            }
        }
    }

    if (!soalSheetKeysFound) {
        const kunciArr = kunciStr && kunciStr.replace(/,/g, '').trim() !== ''
            ? kunciStr.split(',').map(k => k.trim().toUpperCase())
            : Object.values(KUNCI_JAWABAN);
        let keyIdx = 0;
        const limit = totalPG + totalEssay;
        for (let q = 1; q <= limit; q++) {
            const tipeSoal = configMap[q] || (hasConfig ? 'PG' : (q > totalPG ? 'ESSAY' : 'PG'));
            activeTypes[q] = tipeSoal;
            if (tipeSoal !== 'ESSAY' && tipeSoal !== 'ES') {
                activeKeys[q] = kunciArr[keyIdx++] || '';
            }
        }
    }

    return {
        totalPG,
        totalEssay,
        konfigurasiSoal,
        tipeTampilan,
        tipePenilaian,
        sheetTujuan,
        activeKeys,
        activeTypes
    };
}

function recalculateHasilMapel(payload) {
    try {
        const p = payload || {};
        const mapelNama = p.mapelNama || '';
        const mapelKelas = p.mapelKelas || '';
        const spec = resolveMapelGradingSpec(mapelNama, mapelKelas, p.sheetTujuan, {
            jumlahPG: p.jumlahPGOverride,
            kunciJawaban: p.kunciOverride,
            konfigurasiSoal: p.konfigurasiOverride
        });

        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        let sheet = ss.getSheetByName(spec.sheetTujuan);
        if (!sheet && mapelNama && mapelKelas) {
            sheet = ss.getSheetByName(`Hasil_${mapelNama}_${mapelKelas}`);
        }
        if (!sheet) {
            return { success: false, message: `Sheet hasil "${spec.sheetTujuan}" tidak ditemukan.` };
        }

        const lastRow = sheet.getLastRow();
        if (lastRow <= 1) {
            return { success: true, updatedCount: 0, totalPG: spec.totalPG, message: 'Belum ada data jawaban siswa untuk dihitung ulang.' };
        }

        const allValues = sheet.getDataRange().getValues();
        const header = allValues[0] || [];
        const headerTrimmed = header.map(h => (h || '').toString().trim());

        const idxPoints = headerTrimmed.indexOf('Total Points');
        const idxPercent = headerTrimmed.indexOf('Percent');
        const idxBenar = headerTrimmed.indexOf('Jumlah Benar PG');
        const idxSalah = headerTrimmed.indexOf('Jumlah Salah PG');
        const idxKosong = headerTrimmed.indexOf('Jumlah Kosong PG');
        const idxNilaiPG = headerTrimmed.indexOf('Nilai Akhir PG');

        if (idxPoints === -1 || idxNilaiPG === -1) {
            return { success: false, message: 'Format kolom Sheet Hasil tidak dikenali (kolom Total Points / Nilai Akhir PG tidak ditemukan).' };
        }

        let pgStartIndex = headerTrimmed.findIndex(h => h && /^(PG|MJD|BS|IS|ISIAN|PGM|[a-zA-Z]+)\s*1$/i.test(h) && !/^Essay\s*1$/i.test(h));
        if (pgStartIndex === -1) pgStartIndex = 10;

        const qNumToColIdx = {};
        let seqNum = 1;
        for (let c = pgStartIndex; c < headerTrimmed.length; c++) {
            const hStr = headerTrimmed[c];
            if (hStr === 'Nilai Essay' || hStr === 'Nilai Total (Gabungan)' || hStr === 'Status Kamera & Fokus' || /^(Status Kamera|Log Kamera|Essay\s*\d+)$/i.test(hStr)) {
                break;
            }
            const numMatch = hStr.match(/(\d+)$/);
            const qNum = numMatch ? parseInt(numMatch[1], 10) : seqNum;
            qNumToColIdx[qNum] = c;
            seqNum++;
        }

        const ignoredSet = parseQuestionNumberSet(p.ignoredQuestions);
        const bonusSet = parseQuestionNumberSet(p.bonusQuestions);
        const numDataRows = allValues.length - 1;
        const pointsColOut = [];
        const percentColOut = [];
        const benarColOut = [];
        const salahColOut = [];
        const kosongColOut = [];
        const nilaiPGColOut = [];
        let updatedCount = 0;
        let lastEvaluatedCount = 0;

        for (let r = 1; r < allValues.length; r++) {
            const row = allValues[r];
            let totalPoin = 0;
            let benarUtuh = 0;
            let salah = 0;
            let kosong = 0;
            let actualGradesCount = 0;

            for (let q = 1; q <= spec.totalPG; q++) {
                if (ignoredSet.has(q)) continue;
                const tipeSoal = spec.activeTypes[q] || 'PG';
                if (tipeSoal === 'ESSAY' || tipeSoal === 'ES') continue;

                actualGradesCount++;
                const colIdx = qNumToColIdx[q];
                const ans = colIdx !== undefined ? row[colIdx] : '';
                const kunci = spec.activeKeys[q] || '';
                const resEval = evaluateQuestionAnswer(tipeSoal, kunci, ans, bonusSet.has(q));

                totalPoin += resEval.points;
                benarUtuh += resEval.benarUtuh;
                salah += resEval.salah;
                kosong += resEval.kosong;
            }

            const pembagi = actualGradesCount > 0 ? actualGradesCount : (spec.totalPG > 0 ? spec.totalPG : 1);
            lastEvaluatedCount = actualGradesCount;
            const nilaiAkhirBulat = Math.round(((totalPoin / pembagi) * 100) * 100) / 100;
            const totalPoinBulat = Math.round(totalPoin * 100) / 100;

            pointsColOut.push([totalPoinBulat]);
            percentColOut.push([nilaiAkhirBulat]);
            benarColOut.push([benarUtuh]);
            salahColOut.push([salah]);
            kosongColOut.push([kosong]);
            nilaiPGColOut.push([nilaiAkhirBulat]);
            updatedCount++;
        }

        if (idxPoints !== -1) sheet.getRange(2, idxPoints + 1, numDataRows, 1).setValues(pointsColOut);
        if (idxPercent !== -1) sheet.getRange(2, idxPercent + 1, numDataRows, 1).setValues(percentColOut);
        if (idxBenar !== -1) sheet.getRange(2, idxBenar + 1, numDataRows, 1).setValues(benarColOut);
        if (idxSalah !== -1) sheet.getRange(2, idxSalah + 1, numDataRows, 1).setValues(salahColOut);
        if (idxKosong !== -1) sheet.getRange(2, idxKosong + 1, numDataRows, 1).setValues(kosongColOut);
        if (idxNilaiPG !== -1) sheet.getRange(2, idxNilaiPG + 1, numDataRows, 1).setValues(nilaiPGColOut);

        if (p.syncJumlahPG && p.jumlahPGOverride !== undefined && p.jumlahPGOverride !== '') {
            const dbSheet = initDatabaseMapel();
            const dbDisp = dbSheet.getDataRange().getDisplayValues();
            const dbHdr = (dbDisp[0] || []).map(h => (h || '').toString().trim());
            const dbPgIdx = dbHdr.indexOf('Jumlah Soal') !== -1 ? dbHdr.indexOf('Jumlah Soal') : dbHdr.indexOf('Jumlah PG');
            const dbSheetIdx = dbHdr.indexOf('Sheet Tujuan');
            if (dbPgIdx !== -1) {
                const targetS = (spec.sheetTujuan || '').toString().trim().toLowerCase();
                const targetN = mapelNama.toString().trim().toLowerCase();
                const targetK = mapelKelas.toString().trim().toLowerCase();
                for (let i = 1; i < dbDisp.length; i++) {
                    const ms = (dbSheetIdx !== -1 && dbDisp[i][dbSheetIdx] ? dbDisp[i][dbSheetIdx] : '').toString().trim().toLowerCase();
                    const mn = (dbDisp[i][0] || '').toString().trim().toLowerCase();
                    const mk = (dbDisp[i][1] || '').toString().trim().toLowerCase();
                    if ((targetS && ms === targetS) || (targetN && mn === targetN && (!targetK || mk === targetK))) {
                        dbSheet.getRange(i + 1, dbPgIdx + 1).setValue(spec.totalPG);
                        break;
                    }
                }
            }
        }

        SpreadsheetApp.flush();

        return {
            success: true,
            updatedCount,
            totalPG: spec.totalPG,
            activeEvaluated: lastEvaluatedCount,
            message: `Berhasil menghitung ulang nilai ${updatedCount} siswa berdasarkan ${lastEvaluatedCount} soal aktif.`
        };
    } catch (e) {
        Logger.log(`Error recalculateHasilMapel: ${e.toString()}`);
        return { success: false, message: 'Gagal menghitung ulang nilai: ' + e.toString() };
    }
}

function getAnalisisHasil(mapelNama, mapelKelas, sheetTujuanOverride) {
    try {
        const spec = resolveMapelGradingSpec(mapelNama, mapelKelas, sheetTujuanOverride);
        let sheetTujuan = spec.sheetTujuan || sheetTujuanOverride;
        if (!sheetTujuan) {
            sheetTujuan = `Hasil_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
        }
        let sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetTujuan);
        
        if (!sheet) {
            sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(`Hasil_${mapelNama}_${mapelKelas}`);
        }
        
        if (!sheet) {
            return { success: false, message: `Data hasil ujian belum ada di sheet "${sheetTujuan}". Pastikan sheet tersebut ada.` };
        }
        
        const rawData = sheet.getDataRange().getValues();
        const data = rawData.map(row => 
            row.map(cell => (cell instanceof Date) ? cell.getTime() : cell)
        );
        return {
            success: true,
            data: data,
            meta: {
                totalPG: spec.totalPG,
                tipeTampilan: spec.tipeTampilan,
                konfigurasiSoal: spec.konfigurasiSoal,
                activeKeys: spec.activeKeys,
                activeTypes: spec.activeTypes
            }
        };
    } catch (e) {
        return { success: false, message: 'Gagal mengambil data analisis: ' + e.toString() };
    }
}

function saveMapelData(updates) {
    try {
        const sheet = initDatabaseMapel();
        if (!sheet) return { success: false, message: 'Sheet DatabaseMapel tidak ditemukan.' };

        const allValues = sheet.getDataRange().getValues();
        const header = (allValues[0] || []).map(h => (h || '').toString().trim());
        const mapelIdx = header.indexOf('Mata Pelajaran') !== -1 ? header.indexOf('Mata Pelajaran') + 1 : 1;
        const pgIdx = header.indexOf('Jumlah Soal') !== -1 ? header.indexOf('Jumlah Soal') + 1 : (header.indexOf('Jumlah PG') !== -1 ? header.indexOf('Jumlah PG') + 1 : -1);
        const essayIdx = header.indexOf('Jumlah Essay') + 1;
        const waktuIdx = header.indexOf('Waktu Ujian') + 1;
        const configIdx = header.indexOf('Konfigurasi Soal') + 1;
        const kelasIdx = header.indexOf('Kelas') + 1;
        const menuIdx = header.indexOf('Menu Ujian') + 1;
        const calcIdx = header.indexOf('Kalkulator') + 1;
        const acakIdx = header.indexOf('Acak Soal') + 1;
        const showScoreIdx = header.indexOf('Tampilkan Nilai') + 1;
        const kunciSelesaiIdx = header.indexOf('Kunci Selesai') + 1;
        const modeKameraIdx = header.indexOf('Mode Kamera') + 1;

        const writeIfChanged = (rowIdx, colIdx, newVal) => {
            if (colIdx <= 0 || rowIdx < 2 || rowIdx > allValues.length) return false;
            const curVal = allValues[rowIdx - 1][colIdx - 1];
            const curStr = curVal === undefined || curVal === null ? '' : curVal.toString();
            const newStr = newVal === undefined || newVal === null ? '' : newVal.toString();
            if (curStr !== newStr) {
                sheet.getRange(rowIdx, colIdx).setValue(newVal);
                allValues[rowIdx - 1][colIdx - 1] = newVal;
                return true;
            }
            return false;
        };

        const sheetIdx = header.indexOf('Sheet Tujuan') + 1;
        const rowsNeedingRegrade = [];

        // updates is array of { rowIdx, nama, pdfUrl, kunciJawaban, jumlahPG, jumlahEssay, waktuUjian, konfigurasiSoal, kelas, menu, kalkulator, acakSoal, tampilkanNilai, kunciSelesai }
        updates.forEach(u => {
            if (!u || !u.rowIdx || u.rowIdx < 2 || u.rowIdx > allValues.length) return;
            if (u.nama !== undefined && mapelIdx > 0) {
                const oldNama = (allValues[u.rowIdx - 1][mapelIdx - 1] || '').toString().trim();
                const oldKelas = kelasIdx > 0 ? (allValues[u.rowIdx - 1][kelasIdx - 1] || '').toString().trim() : '';
                const newNama = u.nama.toString().trim();
                const newKelas = u.kelas !== undefined ? u.kelas.toString().trim() : oldKelas;

                // Jika nama mata pelajaran berubah, sinkronkan juga nama sheet Soal & Hasil jika ada
                if (oldNama && newNama && oldNama !== newNama) {
                    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
                    // Rename Sheet Bank Soal Satuan jika ada
                    const oldSoalSheetName = `Soal_${oldNama}_${oldKelas}`;
                    const newSoalSheetName = `Soal_${newNama}_${newKelas}`;
                    const soalSheet = ss.getSheetByName(oldSoalSheetName);
                    if (soalSheet && !ss.getSheetByName(newSoalSheetName)) {
                        try {
                            soalSheet.setName(newSoalSheetName);
                        } catch(e) {
                            Logger.log('Could not rename soal sheet: ' + e);
                        }
                    }

                    // Rename Sheet Hasil jika ada
                    const oldHasilSheetName = `Hasil_${oldNama}_${oldKelas}`;
                    const newHasilSheetName = `Hasil_${newNama}_${newKelas}`;
                    const hasilSheet = ss.getSheetByName(oldHasilSheetName);
                    if (hasilSheet && !ss.getSheetByName(newHasilSheetName)) {
                        try {
                            hasilSheet.setName(newHasilSheetName);
                            writeIfChanged(u.rowIdx, 5, newHasilSheetName);
                        } catch(e) {
                            Logger.log('Could not rename hasil sheet: ' + e);
                        }
                    }
                }
                writeIfChanged(u.rowIdx, mapelIdx, newNama);
            }
            if (u.kelas !== undefined) writeIfChanged(u.rowIdx, kelasIdx, u.kelas);
            if (u.menu !== undefined) writeIfChanged(u.rowIdx, menuIdx, u.menu);
            if (u.kalkulator !== undefined) writeIfChanged(u.rowIdx, calcIdx, u.kalkulator);
            if (u.pdfUrl !== undefined) writeIfChanged(u.rowIdx, 4, u.pdfUrl); // Kolom 4: Link PDF
            const keyChanged = u.kunciJawaban !== undefined ? writeIfChanged(u.rowIdx, 6, u.kunciJawaban) : false; // Kolom 6: Kunci Jawaban
            const pgChanged = u.jumlahPG !== undefined ? writeIfChanged(u.rowIdx, pgIdx, u.jumlahPG) : false;
            if (u.jumlahEssay !== undefined) writeIfChanged(u.rowIdx, essayIdx, u.jumlahEssay);
            if (u.waktuUjian !== undefined) writeIfChanged(u.rowIdx, waktuIdx, u.waktuUjian);
            const configChanged = u.konfigurasiSoal !== undefined ? writeIfChanged(u.rowIdx, configIdx, u.konfigurasiSoal) : false;
            if (u.acakSoal !== undefined) writeIfChanged(u.rowIdx, acakIdx, u.acakSoal);
            if (u.tampilkanNilai !== undefined) writeIfChanged(u.rowIdx, showScoreIdx, u.tampilkanNilai);
            if (u.kunciSelesai !== undefined) writeIfChanged(u.rowIdx, kunciSelesaiIdx, normalizeKunciSelesaiMinutes(u.kunciSelesai));
            if (u.modeKamera !== undefined) writeIfChanged(u.rowIdx, modeKameraIdx, normalizeModeKamera(u.modeKamera));

            if (keyChanged || pgChanged || configChanged) {
                const rowArr = allValues[u.rowIdx - 1];
                rowsNeedingRegrade.push({
                    mapelNama: (rowArr[mapelIdx - 1] || '').toString().trim(),
                    mapelKelas: kelasIdx > 0 ? (rowArr[kelasIdx - 1] || '').toString().trim() : '',
                    sheetTujuan: sheetIdx > 0 ? (rowArr[sheetIdx - 1] || '').toString().trim() : ''
                });
            }
        });

        let regradedStudentsTotal = 0;
        let autoRegradeEnabled = true;
        try {
            if (typeof getPengaturan === 'function') {
                const cfgRes = getPengaturan();
                if (cfgRes && cfgRes.success && cfgRes.data && cfgRes.data.autoRegradeOnSave === 'Tidak') {
                    autoRegradeEnabled = false;
                }
            }
        } catch (e) {}

        if (autoRegradeEnabled && rowsNeedingRegrade.length > 0) {
            rowsNeedingRegrade.forEach(item => {
                try {
                    const rgRes = recalculateHasilMapel(item);
                    if (rgRes && rgRes.success && rgRes.updatedCount > 0) {
                        regradedStudentsTotal += rgRes.updatedCount;
                    }
                } catch (e) {
                    Logger.log('Auto regrade error: ' + e.toString());
                }
            });
        }

        const msg = regradedStudentsTotal > 0
            ? `Data berhasil disimpan dan ${regradedStudentsTotal} hasil ujian siswa otomatis dinilai ulang.`
            : 'Data berhasil disimpan.';
        return { success: true, message: msg, regradedCount: regradedStudentsTotal };
    } catch (e) {
        return { success: false, message: 'Error: ' + e.toString() };
    }
}

function validateLogin(username, password) {
    username = (username || '').toString().trim();
    password = (password || '').toString().trim();
    
    Logger.log(`Login attempt: ${username}`);
    
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        // Cek Admin dari DatabaseGuru
        let isAdminValid = false;
        let adminRole = 'admin';
        
        // Cek fallback default admin
        if (username === 'admin' && password === 'admin123') {
            isAdminValid = true;
            adminRole = 'super admin';
        } else {
            const dbGuruSheet = initDatabaseGuru(ss);
            const dbGuruDisplay = dbGuruSheet.getDataRange().getDisplayValues();
            const dbGuruRaw = dbGuruSheet.getDataRange().getValues();
            for (let i = 1; i < dbGuruDisplay.length; i++) {
                const rowUser = (dbGuruDisplay[i][0] || '').toString().trim();
                const rowPassDisp = (dbGuruDisplay[i][2] || '').toString().trim();
                const rowPassRaw = (dbGuruRaw[i] && dbGuruRaw[i][2] !== undefined && dbGuruRaw[i][2] !== null) ? dbGuruRaw[i][2].toString().trim() : '';
                if (rowUser === username && (rowPassDisp === password || rowPassRaw === password)) {
                    isAdminValid = true;
                    adminRole = (dbGuruDisplay[i][3] || '').toString().trim() || 'admin';
                    break;
                }
            }
        }
        
        if (isAdminValid) {
            const mapelsResult = getDatabaseMapel('', true);
            if (!mapelsResult.success) throw new Error("Gagal memuat mata pelajaran");
            logActivity(username, "Masuk (Admin)");
            return { success: true, isAdmin: true, role: adminRole, nama: username, mapels: mapelsResult.data };
        }

        // Cek user & password di DatabaseSiswa
        const dbSheet = initDatabaseSiswa(ss);
        const dbDisplay = dbSheet.getDataRange().getDisplayValues();
        const dbData = dbSheet.getDataRange().getValues();
        const headerSiswa = dbDisplay[0] || [];
        const linkFotoIdx = headerSiswa.indexOf('Link Foto') !== -1 ? headerSiswa.indexOf('Link Foto') : 3;
        const menuIdx = headerSiswa.indexOf('Menu') !== -1 ? headerSiswa.indexOf('Menu') : 4;
        let isValidUser = false;
        let userKelas = '';
        let userLinkFoto = '';
        let userMenu = '';
        
        for (let i = 1; i < dbDisplay.length; i++) {
            // Kolom: 0=Kelas, 1=Nama Siswa, 2=Password, 3=Link Foto, 4=Menu
            const rowNama = (dbDisplay[i][1] || '').toString().trim();
            const rowPassDisp = (dbDisplay[i][2] || '').toString().trim();
            const rowPassRaw = (dbData[i] && dbData[i][2] !== undefined && dbData[i][2] !== null) ? dbData[i][2].toString().trim() : '';
            if (rowNama === username && (rowPassDisp === password || rowPassRaw === password)) {
                isValidUser = true;
                userKelas = (dbDisplay[i][0] || '').toString().trim();
                userLinkFoto = dbDisplay[i][linkFotoIdx] ? dbDisplay[i][linkFotoIdx].toString().trim() : '';
                userMenu = dbDisplay[i][menuIdx] ? dbDisplay[i][menuIdx].toString().trim() : 'Tidak ada';
                break;
            }
        }
        
        if (!isValidUser) {
            return { success: false, message: 'Password atau Username salah!' };
        }
        
        // Fetch mapels difilter berdasarkan kelas siswa dan menu siswa
        const mapelsResult = getDatabaseMapel(userKelas, false, userMenu);
        if (!mapelsResult.success) throw new Error("Gagal memuat mata pelajaran");
        
        logActivity(username, "Masuk");
        return { success: true, isAdmin: false, nama: username, kelas: userKelas, linkFoto: userLinkFoto, mapels: mapelsResult.data };
    } catch (e) {
        Logger.log(`Error validateLogin: ${e.toString()}`);
        return { success: false, message: 'Terjadi kesalahan sistem saat login: ' + e.toString() };
    }
}

// ==================== FUNGSI TAMBAH & HAPUS DATA (ADMIN) ====================

function getDatabaseSiswaFull() {
    try {
        const dbSheet = initDatabaseSiswa();
        const dbData = dbSheet.getDataRange().getDisplayValues();
        let listSiswa = [];
        const header = dbData[0] || [];
        const menuIdx = header.indexOf('Menu');
        const ruangIdx = header.indexOf('Ruang');
        const sesiIdx = header.indexOf('Sesi');
        
        for(let i=1; i<dbData.length; i++) {
             const kelas = (dbData[i][0] || '').toString().trim();
             const nama = (dbData[i][1] || '').toString().trim();
             if(kelas && nama) {
                  listSiswa.push({
                      id: i + 1,
                      kelas: kelas,
                      nama: nama,
                      password: (dbData[i][2] || '').toString().trim(),
                      linkFoto: (dbData[i][3] || '').toString().trim(),
                      menu: menuIdx !== -1 && dbData[i][menuIdx] ? dbData[i][menuIdx].toString().trim() : 'Tidak ada',
                      ruang: ruangIdx !== -1 && dbData[i][ruangIdx] ? dbData[i][ruangIdx].toString().trim() : 'R1',
                      sesi: sesiIdx !== -1 && dbData[i][sesiIdx] ? dbData[i][sesiIdx].toString().trim() : '1'
                  });
             }
        }
        return {success: true, data: listSiswa};
    } catch(e) {
        return {success: false, message: e.toString()};
    }
}

function deleteMapel(rowIndices) {
    try {
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_DATABASE_MAPEL);
        if (!sheet) return { success: false, message: 'Sheet DatabaseMapel tidak ditemukan.' };
        
        // Hapus dari indeks terbesar ke terkecil agar tidak menggeser baris yang belum dihapus
        rowIndices.sort((a, b) => b - a);
        rowIndices.forEach(rowIdx => {
            sheet.deleteRow(rowIdx);
        });
        
        return { success: true, message: 'Berhasil menghapus ujian.' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function deleteSiswa(rowIndices) {
    try {
        const sheet = initDatabaseSiswa();
        
        rowIndices.sort((a, b) => b - a);
        rowIndices.forEach(rowIdx => {
            sheet.deleteRow(rowIdx);
        });
        
        return { success: true, message: 'Berhasil menghapus siswa.' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function parseKonfigurasiSoalMap(configStr) {
    let map = {};
    if (configStr) {
        const regex = /(\d+)(?:\s*[-–—]\s*(\d+))?\s*:\s*([a-zA-Z0-9]+)/g;
        let match;
        while ((match = regex.exec(configStr)) !== null) {
            const start = parseInt(match[1], 10);
            const end = match[2] ? parseInt(match[2], 10) : start;
            const type = match[3].toUpperCase();
            if (!isNaN(start) && !isNaN(end) && start <= end) {
                for (let k = start; k <= end; k++) {
                    map[k] = type;
                }
            }
        }
    }
    return map;
}

function addMapel(data) {
    try {
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_DATABASE_MAPEL);
        if (!sheet) return { success: false, message: 'Sheet DatabaseMapel tidak ditemukan.' };
        
        const tipePenilaianString = data.tipePenilaian === 'Gabungan' ? `Gabungan:${data.bobotPG}:${data.bobotEssay}` : 'Terpisah';
        const tipeTampilan = data.tipeTampilan || 'PDF Embed';
        
        sheet.appendRow([
            data.namaMapel,
            data.kelas,
            data.token || '',
            data.pdfUrl || '',
            data.sheetTujuan || `Hasil_${data.namaMapel}_${data.kelas}`,
            data.kunciJawaban || '',
            'Aktif',
            data.jumlahPG !== undefined && data.jumlahPG !== '' ? data.jumlahPG : 40,
            data.jumlahEssay !== undefined && data.jumlahEssay !== '' ? data.jumlahEssay : 5,
            data.waktuUjian || 90,
            data.opsiPG || 5,
            data.konfigurasiSoal || '',
            tipePenilaianString,
            data.menu || '',
            data.kalkulator || 'Tidak',
            tipeTampilan,
            data.acakSoal || 'Ya',
            data.tampilkanNilai || 'Ya',
            normalizeKunciSelesaiMinutes(data.kunciSelesai),
            normalizeModeKamera(data.modeKamera)
        ]);

        if (tipeTampilan === 'Soal Satuan') {
            initSheetSoal(`Soal_${data.namaMapel}_${data.kelas}`);
        }
        
        // Buat sheet hasil baru jika belum ada
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const targetName = data.sheetTujuan || `Hasil_${data.namaMapel}_${data.kelas}`;
        let sheetHasil = ss.getSheetByName(targetName);
        if (!sheetHasil) {
             sheetHasil = ss.insertSheet(targetName);
             const header = [
                'Submission Time', 'Nama Siswa', 'Total Points', 'Percent', 'Times Submitted',
                'Jumlah Benar PG', 'Jumlah Salah PG', 'Jumlah Kosong PG', 'Nilai Akhir PG', 'Status Kecurangan'
             ];
             const pgCount = data.jumlahPG !== undefined && data.jumlahPG !== '' ? parseInt(data.jumlahPG) : 40;
             const essayCount = data.jumlahEssay !== undefined && data.jumlahEssay !== '' ? parseInt(data.jumlahEssay) : 5;
             const configMap = parseKonfigurasiSoalMap(data.konfigurasiSoal);
             for(let i=1; i<=pgCount; i++) {
                 const tipe = configMap[i] || 'PG';
                 header.push(`${tipe} ${i}`);
             }
             if (data.tipePenilaian === 'Gabungan') {
                 header.push('Nilai Essay', 'Nilai Total (Gabungan)');
             }
             for(let i=1; i<=essayCount; i++) {
                 header.push(`Essay ${i}`);
             }
             sheetHasil.appendRow(header);
             
             // Format header
             sheetHasil.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#f3f3f3');
        }
        
        return { success: true, message: 'Mata pelajaran berhasil ditambahkan' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function refreshAllMapelTokens() {
    try {
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_DATABASE_MAPEL);
        if (!sheet) return { success: false, message: 'Sheet DatabaseMapel tidak ditemukan.' };
        
        const data = sheet.getDataRange().getValues();
        const numRows = data.length;
        if (numRows <= 1) return { success: true, message: 'Tidak ada data mapel.' };
        
        const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
        const tokens = [];
        for (let i = 1; i < numRows; i++) {
            let token = '';
            for (let j = 0; j < 6; j++) {
                token += chars.charAt(Math.floor(Math.random() * chars.length));
            }
            tokens.push([token]);
        }
        
        // Kolom 3 adalah Token (C)
        sheet.getRange(2, 3, tokens.length, 1).setValues(tokens);
        return { success: true, message: 'Semua token berhasil diperbarui secara acak.' };
    } catch (e) {
        return { success: false, message: 'Gagal memperbarui: ' + e.toString() };
    }
}

// ==================== FUNGSI BANK SOAL SATUAN ====================

function initSheetSoal(sheetName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        const header = ['No Soal', 'Tipe', 'Teks Soal', 'Gambar Base64'];
        for (let i = 65; i <= 79; i++) { // A to O
            header.push('Opsi ' + String.fromCharCode(i));
        }
        header.push('Kunci Jawaban');
        sheet.appendRow(header);
        sheet.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#f3f3f3');
    }
    return sheet;
}

function getDaftarSoal(mapelNama, mapelKelas) {
    try {
        const sheetName = `Soal_${mapelNama}_${mapelKelas}`;
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
        if (!sheet) return { success: true, data: [] };

        const data = sheet.getDataRange().getValues();
        if (data.length < 2) return { success: true, data: [] };

        // Baca header row untuk menentukan posisi kolom secara dinamis
        const headers = data[0].map(h => h.toString().trim());
        const colNo      = headers.indexOf('No Soal');
        const colTipe    = headers.indexOf('Tipe');
        const colTeks    = headers.indexOf('Teks Soal');
        const colGambar  = headers.indexOf('Gambar Base64');
        const colKunci   = headers.indexOf('Kunci Jawaban');

        // Temukan posisi semua kolom Opsi (A, B, C, ... O)
        const opsiCols = {};
        const letters = ['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O'];
        letters.forEach(l => {
            const idx = headers.indexOf('Opsi ' + l);
            if (idx !== -1) opsiCols[l] = idx;
        });

        const soalList = [];
        for (let i = 1; i < data.length; i++) {
            if (!data[i][colNo]) continue;
            let soalObj = {
                no:     data[i][colNo],
                tipe:   data[i][colTipe] || '',
                teks:   data[i][colTeks] || '',
                gambar: colGambar !== -1 ? (data[i][colGambar] || '') : '',
                kunci:  colKunci !== -1 ? (data[i][colKunci] || '') : ''
            };
            // Baca setiap opsi dari kolom yang ditemukan di header
            letters.forEach(l => {
                if (opsiCols[l] !== undefined) {
                    soalObj['opsi' + l] = data[i][opsiCols[l]] || '';
                } else {
                    soalObj['opsi' + l] = '';
                }
            });
            soalList.push(soalObj);
        }
        return { success: true, data: soalList };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}


function simpanSoal(mapelNama, mapelKelas, soalData) {
    try {
        const sheetName = `Soal_${mapelNama}_${mapelKelas}`;
        let sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
        if (!sheet) {
            sheet = initSheetSoal(sheetName);
        }
        
        const data = sheet.getDataRange().getValues();
        let foundRow = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][0].toString() === soalData.no.toString()) {
                foundRow = i + 1;
                break;
            }
        }

        const rowData = [
            soalData.no,
            soalData.tipe,
            soalData.teks,
            soalData.gambar || ''
        ];
        for (let code = 65; code <= 79; code++) { // A to O
            rowData.push(soalData['opsi' + String.fromCharCode(code)] || '');
        }
        rowData.push(soalData.kunci || '');

        if (foundRow !== -1) {
            sheet.getRange(foundRow, 1, 1, rowData.length).setValues([rowData]);
        } else {
            sheet.appendRow(rowData);
        }
        return { success: true, message: 'Soal berhasil disimpan' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function importSoalBatch(mapelNama, mapelKelas, soalList, replaceExisting) {
    try {
        if (!mapelNama || !mapelKelas) {
            return { success: false, message: 'Nama mapel atau kelas tidak valid.' };
        }
        if (!Array.isArray(soalList) || soalList.length === 0) {
            return { success: false, message: 'Tidak ada data soal untuk diimport.' };
        }

        const sheetName = `Soal_${mapelNama}_${mapelKelas}`;
        let sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
        if (!sheet) {
            sheet = initSheetSoal(sheetName);
        }

        const buildRow = (s) => {
            const row = [
                s.no,
                s.tipe || 'PG',
                s.teks || '',
                s.gambar || ''
            ];
            for (let code = 65; code <= 79; code++) { // A to O
                row.push(s['opsi' + String.fromCharCode(code)] || '');
            }
            row.push(s.kunci || '');
            return row;
        };

        if (replaceExisting) {
            const lastRow = sheet.getLastRow();
            if (lastRow > 1) {
                sheet.deleteRows(2, lastRow - 1);
            }
            const rowsToWrite = soalList.map(buildRow);
            sheet.getRange(2, 1, rowsToWrite.length, rowsToWrite[0].length).setValues(rowsToWrite);
            return { success: true, message: `${rowsToWrite.length} soal berhasil diimport (menggantikan soal lama).`, count: rowsToWrite.length };
        }

        const data = sheet.getDataRange().getValues();
        const existingMap = {};
        for (let i = 1; i < data.length; i++) {
            const noKey = (data[i][0] || '').toString().trim();
            if (noKey) existingMap[noKey] = i + 1;
        }

        const newRows = [];
        let updatedCount = 0;
        soalList.forEach(s => {
            const row = buildRow(s);
            const noKey = (s.no || '').toString().trim();
            if (noKey && existingMap[noKey]) {
                sheet.getRange(existingMap[noKey], 1, 1, row.length).setValues([row]);
                updatedCount++;
            } else {
                newRows.push(row);
            }
        });

        if (newRows.length > 0) {
            const startRow = sheet.getLastRow() + 1;
            sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
        }

        return {
            success: true,
            message: `Berhasil mengimport ${newRows.length} soal baru${updatedCount > 0 ? ` dan memperbarui ${updatedCount} soal` : ''}.`,
            count: newRows.length + updatedCount
        };
    } catch (e) {
        return { success: false, message: 'Gagal import soal: ' + e.toString() };
    }
}

function hapusSoal(mapelNama, mapelKelas, noSoal) {
    try {
        const sheetName = `Soal_${mapelNama}_${mapelKelas}`;
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
        if (!sheet) return { success: false, message: 'Sheet tidak ditemukan' };

        const data = sheet.getDataRange().getValues();
        let foundRow = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][0].toString() === noSoal.toString()) {
                foundRow = i + 1;
                break;
            }
        }
        if (foundRow !== -1) {
            sheet.deleteRow(foundRow);
            return { success: true, message: 'Soal berhasil dihapus' };
        }
        return { success: false, message: 'Soal tidak ditemukan' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function getSoalUjian(mapelNama, mapelKelas) {
    try {
        const sheetName = `Soal_${mapelNama}_${mapelKelas}`;
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
        if (!sheet) return { success: false, message: 'Sheet bank soal tidak ditemukan.' };

        const data = sheet.getDataRange().getValues();
        const headers = data[0] || [];
        const kunciIdx = headers.indexOf('Kunci Jawaban');
        const soalList = [];
        for (let i = 1; i < data.length; i++) {
            if (!data[i][0]) continue;
            let soalObj = {
                no: data[i][0],
                tipe: data[i][1],
                teks: data[i][2],
                gambar: data[i][3] || '',
                opsiA: data[i][4] || '',
                opsiB: data[i][5] || '',
                opsiC: data[i][6] || '',
                opsiD: data[i][7] || '',
                opsiE: data[i][8] || ''
                // KUNCI JAWABAN TIDAK DISERTAKAN!
            };
            let colIdx = 9; // Perbaikan: F harusnya index ke-9
            for (let code = 70; code <= 90; code++) { // F to Z
                // Jangan membaca kolom Kunci Jawaban (atau kolom setelahnya) sebagai opsi
                if (colIdx < data[i].length && (kunciIdx === -1 || colIdx < kunciIdx)) {
                    soalObj['opsi' + String.fromCharCode(code)] = data[i][colIdx] || '';
                } else {
                    soalObj['opsi' + String.fromCharCode(code)] = '';
                }
                colIdx++;
            }
            soalList.push(soalObj);
        }
        return { success: true, data: soalList };
    } catch(e) {
        return { success: false, message: 'Gagal memuat soal: ' + e.toString() };
    }
}

function addSiswa(data) {
    try {
        const sheet = initDatabaseSiswa();
        let lastCol = Math.max(7, sheet.getLastColumn());
        let header = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
        let menuCol = header.indexOf('Menu') !== -1 ? header.indexOf('Menu') + 1 : 5;
        let ruangCol = header.indexOf('Ruang') !== -1 ? header.indexOf('Ruang') + 1 : 6;
        let sesiCol = header.indexOf('Sesi') !== -1 ? header.indexOf('Sesi') + 1 : 7;

        let rowData = new Array(lastCol).fill('');
        rowData[0] = data.kelas;
        rowData[1] = data.namaSiswa;
        rowData[2] = data.password;
        rowData[3] = data.linkFoto || '';
        rowData[menuCol - 1] = data.menu || 'Tidak ada';
        rowData[ruangCol - 1] = data.ruang || 'R1';
        rowData[sesiCol - 1] = data.sesi || '1';

        sheet.appendRow(rowData);
        return { success: true, message: 'Siswa berhasil ditambahkan' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function importSiswaBatch(dataArray) {
    try {
        const sheet = initDatabaseSiswa();
        if (dataArray && dataArray.length > 0) {
            const startRow = sheet.getLastRow() + 1;
            sheet.getRange(startRow, 1, dataArray.length, dataArray[0].length).setValues(dataArray);
            return { success: true, message: dataArray.length + ' siswa berhasil diimport' };
        }
        return { success: false, message: 'Data kosong' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function editSiswa(rowIdx, data) {
    try {
        const sheet = initDatabaseSiswa();
        let lastCol = Math.max(7, sheet.getLastColumn());
        let header = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
        let menuCol = header.indexOf('Menu') !== -1 ? header.indexOf('Menu') + 1 : 5;
        let ruangCol = header.indexOf('Ruang') !== -1 ? header.indexOf('Ruang') + 1 : 6;
        let sesiCol = header.indexOf('Sesi') !== -1 ? header.indexOf('Sesi') + 1 : 7;

        sheet.getRange(rowIdx, 1, 1, 3).setValues([[data.kelas, data.namaSiswa, data.password]]);
        sheet.getRange(rowIdx, 4).setValue(data.linkFoto || '');
        sheet.getRange(rowIdx, menuCol).setValue(data.menu || 'Tidak ada');
        sheet.getRange(rowIdx, ruangCol).setValue(data.ruang || 'R1');
        sheet.getRange(rowIdx, sesiCol).setValue(data.sesi || '1');
        return { success: true, message: 'Data siswa berhasil diubah' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function assignRuangSesiSiswa(ids, ruang, sesi) {
    try {
        const sheet = initDatabaseSiswa();
        let lastCol = Math.max(7, sheet.getLastColumn());
        let header = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
        let ruangCol = header.indexOf('Ruang') !== -1 ? header.indexOf('Ruang') + 1 : 6;
        let sesiCol = header.indexOf('Sesi') !== -1 ? header.indexOf('Sesi') + 1 : 7;

        if (Array.isArray(ids)) {
            ids.forEach(id => {
                let row = parseInt(id, 10);
                if (row > 1) {
                    if (ruang) sheet.getRange(row, ruangCol).setValue(ruang);
                    if (sesi) sheet.getRange(row, sesiCol).setValue(sesi);
                }
            });
        }
        return { success: true, message: 'Ruang dan Sesi berhasil diperbarui' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function getAdministrasiFilterOptions() {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const dbSheet = initDatabaseSiswa(ss);
        const dbData = dbSheet.getDataRange().getDisplayValues();
        const header = dbData[0] || [];

        let kelasIdx = header.findIndex(h => h && /^kelas/i.test(h.toString().trim()));
        if (kelasIdx === -1) kelasIdx = header.findIndex(h => h && /kelas/i.test(h.toString().trim()));
        if (kelasIdx === -1) kelasIdx = 0;

        let ruangIdx = header.findIndex(h => h && /ruang/i.test(h.toString().trim()));
        let sesiIdx = header.findIndex(h => h && /sesi/i.test(h.toString().trim()));

        let kelasSet = new Set();
        let ruangSet = new Set();
        let sesiSet = new Set();

        for (let i = 1; i < dbData.length; i++) {
            if (kelasIdx !== -1 && dbData[i][kelasIdx]) {
                const kVal = dbData[i][kelasIdx].toString().trim();
                if (kVal) kelasSet.add(kVal);
            }
            if (ruangIdx !== -1 && dbData[i][ruangIdx]) {
                const rVal = dbData[i][ruangIdx].toString().trim();
                if (rVal) ruangSet.add(rVal);
            }
            if (sesiIdx !== -1 && dbData[i][sesiIdx]) {
                const sVal = dbData[i][sesiIdx].toString().trim();
                if (sVal) sesiSet.add(sVal);
            }
        }

        const sortedKelas = Array.from(kelasSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
        const sortedRuang = Array.from(ruangSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
        const sortedSesi = Array.from(sesiSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));

        return {
            success: true,
            kelasList: ['Semua Kelas', ...sortedKelas],
            ruangList: ['Semua Ruang', ...sortedRuang],
            sesiList: ['Semua Sesi', ...sortedSesi]
        };
    } catch (e) {
        Logger.log('Error getAdministrasiFilterOptions: ' + e.toString());
        return {
            success: false,
            message: e.toString(),
            kelasList: ['Semua Kelas'],
            ruangList: ['Semua Ruang'],
            sesiList: ['Semua Sesi']
        };
    }
}

function getAdministrasiUjianData(mapelNama, kelasNama, ruangFilter, sesiFilter, mapelKelasOverride) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

        // Helper untuk cek apakah filter bernilai "Semua" / wildcard
        function isAllMatch(val) {
            if (!val) return true;
            const v = val.toString().trim().toLowerCase();
            return v === '' ||
                   v === 'semua' ||
                   v === 'all' ||
                   v === 'semua kelas' ||
                   v === 'semua ruang' ||
                   v === 'semua sesi' ||
                   v.startsWith('semua ') ||
                   v === 'kelas' ||
                   v === 'ruang' ||
                   v === 'sesi';
        }

        // 0. Cari metadata mapel terlebih dahulu (termasuk Menu Ujian)
        let mapelObj = null;
        const sheetMapel = initDatabaseMapel();
        const dataMapel = sheetMapel.getDataRange().getValues();
        const mHeader = dataMapel[0] || [];
        const mNamaIdx = mHeader.findIndex(h => h && /mata pelajaran|mapel/i.test(h.toString().trim()));
        const mKelasIdx = mHeader.findIndex(h => h && /kelas/i.test(h.toString().trim()));
        const mSheetIdx = mHeader.findIndex(h => h && /sheet/i.test(h.toString().trim()));
        const mWaktuIdx = mHeader.findIndex(h => h && /waktu/i.test(h.toString().trim()));
        const mTokenIdx = mHeader.findIndex(h => h && /token/i.test(h.toString().trim()));
        const mMenuIdx = mHeader.findIndex(h => h && /menu/i.test(h.toString().trim()));

        let targetMName = (mapelNama || '').toString().trim().toLowerCase();
        let targetMKelas = (mapelKelasOverride || '').toString().trim().toLowerCase();
        let targetMObj = null;

        if (targetMName) {
            for (let i = 1; i < dataMapel.length; i++) {
                const mn = (mNamaIdx !== -1 && dataMapel[i][mNamaIdx] ? dataMapel[i][mNamaIdx] : dataMapel[i][0] || '').toString().trim();
                const mk = (mKelasIdx !== -1 && dataMapel[i][mKelasIdx] ? dataMapel[i][mKelasIdx] : dataMapel[i][1] || '').toString().trim();
                const nameMatch = (mn.toLowerCase() === targetMName);
                const kelasMatch = !targetMKelas || (mk.toLowerCase() === targetMKelas);
                if (nameMatch && kelasMatch) {
                    targetMObj = {
                        nama: mn,
                        kelas: mk,
                        menu: mMenuIdx !== -1 && dataMapel[i][mMenuIdx] ? dataMapel[i][mMenuIdx].toString().trim() : '',
                        sheetTujuan: mSheetIdx !== -1 && dataMapel[i][mSheetIdx] ? dataMapel[i][mSheetIdx].toString().trim() : null,
                        waktuUjian: mWaktuIdx !== -1 && dataMapel[i][mWaktuIdx] ? dataMapel[i][mWaktuIdx] : 90,
                        token: mTokenIdx !== -1 ? dataMapel[i][mTokenIdx] : ''
                    };
                    break;
                }
            }
            if (!targetMObj) {
                for (let i = 1; i < dataMapel.length; i++) {
                    const mn = (mNamaIdx !== -1 && dataMapel[i][mNamaIdx] ? dataMapel[i][mNamaIdx] : dataMapel[i][0] || '').toString().trim();
                    const mk = (mKelasIdx !== -1 && dataMapel[i][mKelasIdx] ? dataMapel[i][mKelasIdx] : dataMapel[i][1] || '').toString().trim();
                    if (mn.toLowerCase() === targetMName || mn.toLowerCase().includes(targetMName) || targetMName.includes(mn.toLowerCase())) {
                        targetMObj = {
                            nama: mn,
                            kelas: mk,
                            menu: mMenuIdx !== -1 && dataMapel[i][mMenuIdx] ? dataMapel[i][mMenuIdx].toString().trim() : '',
                            sheetTujuan: mSheetIdx !== -1 && dataMapel[i][mSheetIdx] ? dataMapel[i][mSheetIdx].toString().trim() : null,
                            waktuUjian: mWaktuIdx !== -1 && dataMapel[i][mWaktuIdx] ? dataMapel[i][mWaktuIdx] : 90,
                            token: mTokenIdx !== -1 ? dataMapel[i][mTokenIdx] : ''
                        };
                        break;
                    }
                }
            }
        }
        mapelObj = targetMObj || (mapelNama ? { nama: mapelNama, kelas: kelasNama || 'Semua', menu: '' } : null);
        const mapelMenuStr = (mapelObj && mapelObj.menu) ? mapelObj.menu.toString().trim() : '';
        const mapelMenuArr = mapelMenuStr ? mapelMenuStr.split(',').map(m => m.trim().toUpperCase()).filter(m => m !== '' && m !== 'SEMUA' && m !== 'ALL' && m !== 'SEMUA MENU') : [];

        // 1. Ambil data semua siswa dari DatabaseSiswa (sebagai sumber utama jumlah peserta terdaftar)
        const sheetSiswa = initDatabaseSiswa(ss);
        const dbData = sheetSiswa.getDataRange().getValues();
        const header = dbData[0] || [];

        let kelasIdx = 0;
        let namaIdx = 1;
        let passIdx = 2;
        let menuIdx = header.findIndex(h => h && /^menu/i.test(h.toString().trim()));
        if (menuIdx === -1) menuIdx = 4;
        let ruangIdx = header.findIndex(h => h && /ruang/i.test(h.toString().trim()));
        let sesiIdx = header.findIndex(h => h && /sesi/i.test(h.toString().trim()));

        const foundK = header.findIndex(h => h && /^kelas/i.test(h.toString().trim()));
        if (foundK !== -1) kelasIdx = foundK;
        const foundN = header.findIndex(h => h && /nama/i.test(h.toString().trim()));
        if (foundN !== -1) namaIdx = foundN;
        const foundP = header.findIndex(h => h && /pass|nisn|user/i.test(h.toString().trim()));
        if (foundP !== -1) passIdx = foundP;

        let studentsInScope = [];
        let allKelasSet = new Set();
        let allRuangSet = new Set();
        let allSesiSet = new Set();

        for (let i = 1; i < dbData.length; i++) {
            const k = (dbData[i][kelasIdx] !== undefined && dbData[i][kelasIdx] !== null) ? dbData[i][kelasIdx].toString().trim() : '';
            const n = (dbData[i][namaIdx] !== undefined && dbData[i][namaIdx] !== null) ? dbData[i][namaIdx].toString().trim() : '';
            const p = (dbData[i][passIdx] !== undefined && dbData[i][passIdx] !== null) ? dbData[i][passIdx].toString().trim() : '';
            const mVal = (menuIdx !== -1 && dbData[i][menuIdx] !== undefined && dbData[i][menuIdx] !== null) ? dbData[i][menuIdx].toString().trim() : '';
            const r = (ruangIdx !== -1 && dbData[i][ruangIdx] !== undefined && dbData[i][ruangIdx] !== null) ? dbData[i][ruangIdx].toString().trim() : '';
            const s = (sesiIdx !== -1 && dbData[i][sesiIdx] !== undefined && dbData[i][sesiIdx] !== null) ? dbData[i][sesiIdx].toString().trim() : '';

            if (!k || !n) continue;

            if (k) allKelasSet.add(k);
            if (r) allRuangSet.add(r);
            if (s) allSesiSet.add(s);

            // Filter kelas (jika bukan "Semua Kelas" / wildcard)
            if (!isAllMatch(kelasNama)) {
                const targetK = kelasNama.toString().trim().toLowerCase();
                const studentK = k.toString().trim().toLowerCase();
                let isMatch = (studentK === targetK);
                if (!isMatch) {
                    const parts = targetK.split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
                    for (let part of parts) {
                        if (isAllMatch(part) || studentK === part || studentK.startsWith(part + ' ') || studentK.startsWith(part + '-')) {
                            isMatch = true;
                            break;
                        }
                        try {
                            const regex = new RegExp('\\b' + part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b', 'i');
                            if (regex.test(studentK)) {
                                isMatch = true;
                                break;
                            }
                        } catch (e) {}
                    }
                }
                if (!isMatch) continue;
            }

            // Filter menu mata pelajaran (jika mapel memiliki Menu Ujian khusus)
            if (mapelMenuArr.length > 0) {
                if (!mapelMenuArr.includes(mVal.toUpperCase())) {
                    continue;
                }
            }

            // Filter ruang (jika dipilih ruang spesifik selain Semua Ruang)
            if (!isAllMatch(ruangFilter)) {
                const targetR = ruangFilter.toString().trim().toLowerCase().replace(/^ruang\s*/i, '');
                const studentR = r.toString().trim().toLowerCase().replace(/^ruang\s*/i, '');
                if (studentR !== targetR) continue;
            }

            // Filter sesi (jika dipilih sesi spesifik selain Semua Sesi)
            if (!isAllMatch(sesiFilter)) {
                const targetS = sesiFilter.toString().trim().toLowerCase().replace(/^sesi\s*/i, '');
                const studentS = s.toString().trim().toLowerCase().replace(/^sesi\s*/i, '');
                if (studentS !== targetS) continue;
            }

            studentsInScope.push({
                rowId: i + 1,
                kelas: k,
                nama: n,
                nisn: p,
                menu: mVal || '-',
                ruang: r || '-',
                sesi: s || '-'
            });
        }

        // 2. Ambil data dari sheet Rekap Nilai / Hasil Ujian
        // Siswa yang ada nilainya di rekap dianggap HADIR, yang tidak ada nilainya dianggap TIDAK HADIR
        let submitMap = {}; // nama/nisn -> { hadir: true, nilai: '...', timestamp: '...' }

        // Kumpulkan kandidat sheet hasil ujian yang sesuai dengan mapel
        let candidateSheets = [];
        if (mapelObj) {
            if (mapelObj.sheetTujuan) {
                const s1 = ss.getSheetByName(mapelObj.sheetTujuan);
                if (s1 && !candidateSheets.includes(s1)) candidateSheets.push(s1);
            }
            if (mapelObj.nama && mapelObj.kelas) {
                const s2 = ss.getSheetByName(`Hasil_${mapelObj.nama}_${mapelObj.kelas}`);
                if (s2 && !candidateSheets.includes(s2)) candidateSheets.push(s2);
            }
            if (mapelObj.nama) {
                const s3 = ss.getSheetByName(`Hasil_${mapelObj.nama}`);
                if (s3 && !candidateSheets.includes(s3)) candidateSheets.push(s3);
            }
        }

        // Jika belum ditemukan atau untuk pencarian menyeluruh, periksa semua sheet berawalan 'Hasil_'
        if (candidateSheets.length === 0 && targetMName) {
            const allSheets = ss.getSheets();
            for (let sh of allSheets) {
                const sNameLower = sh.getName().toLowerCase();
                if (sNameLower.startsWith('hasil_') && (sNameLower.includes(targetMName) || targetMName.includes(sNameLower.replace('hasil_', '').trim()))) {
                    candidateSheets.push(sh);
                }
            }
        }

        // Ekstraksi nilai & data pengerjaan siswa dari candidateSheets
        candidateSheets.forEach(sheetHasil => {
            const hasilData = sheetHasil.getDataRange().getValues();
            if (hasilData.length > 1) {
                const hHeader = hasilData[0];
                let hNamaIdx = hHeader.indexOf('Nama Siswa');
                if (hNamaIdx === -1) hNamaIdx = hHeader.indexOf('Nama Lengkap');
                if (hNamaIdx === -1) hNamaIdx = hHeader.indexOf('Nama');
                if (hNamaIdx === -1) hNamaIdx = hHeader.findIndex(h => h && h.toString().toLowerCase().includes('nama'));
                if (hNamaIdx === -1) hNamaIdx = 1;

                let hNisnIdx = hHeader.indexOf('NISN');
                if (hNisnIdx === -1) hNisnIdx = hHeader.indexOf('Username');
                if (hNisnIdx === -1) hNisnIdx = hHeader.indexOf('Password');
                if (hNisnIdx === -1) hNisnIdx = hHeader.findIndex(h => h && /nisn|user|pass/i.test(h.toString()));

                let hNilaiIdx = hHeader.indexOf('Nilai Total (Gabungan)');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.indexOf('Nilai Akhir PG');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.indexOf('Total Points');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.indexOf('Nilai Akhir');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.indexOf('Score');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.indexOf('Skor');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.indexOf('Nilai');
                if (hNilaiIdx === -1) hNilaiIdx = hHeader.findIndex(h => h && /nilai|score|skor|point/i.test(h.toString()));

                let hTimeIdx = hHeader.indexOf('Timestamp');
                if (hTimeIdx === -1) hTimeIdx = 0;

                let hStatusIdx = hHeader.indexOf('Status Kecurangan');
                if (hStatusIdx === -1) hStatusIdx = hHeader.findIndex(h => h && /status|kecurangan/i.test(h.toString()));

                for (let j = 1; j < hasilData.length; j++) {
                    const namaS = (hasilData[j][hNamaIdx] || '').toString().trim();
                    const nisnS = (hNisnIdx !== -1 && hasilData[j][hNisnIdx]) ? hasilData[j][hNisnIdx].toString().trim() : '';
                    let nilaiS = (hNilaiIdx !== -1 && hasilData[j][hNilaiIdx] !== undefined && hasilData[j][hNilaiIdx] !== null) ? hasilData[j][hNilaiIdx] : '';

                    if (typeof nilaiS === 'string' && nilaiS.includes('/')) {
                        nilaiS = nilaiS.split('/')[0].trim();
                    }

                    // Logika kehadiran: Siswa yang ada nilainya di sheet hasil dianggap HADIR
                    let isSubmitted = false;
                    if (nilaiS !== '' && nilaiS !== null && nilaiS !== undefined && nilaiS !== '-') {
                        isSubmitted = true;
                    } else if (hTimeIdx !== -1 && hasilData[j][hTimeIdx]) {
                        isSubmitted = true;
                    }

                    const rawTs = hTimeIdx !== -1 ? (hasilData[j][hTimeIdx] || '') : '';
                    const safeTs = (rawTs instanceof Date) ? rawTs.getTime() : rawTs;
                    const record = {
                        hadir: isSubmitted,
                        nilai: (nilaiS instanceof Date) ? nilaiS.getTime() : nilaiS,
                        timestamp: safeTs,
                        statusKecurangan: hStatusIdx !== -1 ? (hasilData[j][hStatusIdx] || 'Normal').toString() : 'Normal'
                    };

                    if (namaS) submitMap[namaS.toLowerCase().replace(/\s+/g, ' ')] = record;
                    if (nisnS) submitMap[nisnS.toLowerCase().replace(/\s+/g, ' ')] = record;
                }
            }
        });

        // 3. Klasifikasikan kehadiran siswa: siswa dengan nilai = Hadir, tanpa nilai = Tidak Hadir
        let totalHadir = 0;
        let totalTidakHadir = 0;
        let siswaHadir = [];
        let siswaTidakHadir = [];

        const allStudentsList = studentsInScope.map((s, idx) => {
            const keyName = (s.nama || '').toString().toLowerCase().trim().replace(/\s+/g, ' ');
            const keyNisn = (s.nisn || '').toString().toLowerCase().trim().replace(/\s+/g, ' ');
            const info = submitMap[keyName] || (keyNisn ? submitMap[keyNisn] : null);

            const isHadir = !!(info && info.hadir);
            if (isHadir) {
                totalHadir++;
            } else {
                totalTidakHadir++;
            }

            const item = {
                ...s,
                no: idx + 1,
                username: s.nisn || '-',
                password: s.nisn || '-',
                hadir: isHadir,
                nilai: info ? info.nilai : '',
                timestamp: info ? info.timestamp : '',
                keterangan: isHadir ? 'Hadir' : 'Tidak Hadir'
            };

            if (isHadir) {
                siswaHadir.push(item);
            } else {
                siswaTidakHadir.push(item);
            }
            return item;
        });

        // 4. Ambil data pengaturan sekolah langsung dari DatabasePengaturan
        const settingsRes = getPengaturan();
        let pengaturan = (settingsRes && settingsRes.success && settingsRes.data) ? settingsRes.data : {};

        let finalLogoUrl = (pengaturan.logoUrl || '').toString().trim();
        if (finalLogoUrl && finalLogoUrl.includes('drive.google.com')) {
            const driveMatch = finalLogoUrl.match(/[-\w]{25,}/);
            if (driveMatch) {
                finalLogoUrl = 'https://drive.google.com/uc?export=view&id=' + driveMatch[0];
            }
        }
        if (!finalLogoUrl) {
            finalLogoUrl = 'https://blogger.googleusercontent.com/img/b/R29vZ2xl/AVvXsEga8iu5_hzK50eqht7MuQC8lykKThY1txnVRFbjt5_S0FhUiMSf-FuO0cATQ70ZbgSZfdd92D0wk33qCop3PZApN0JGtw3nM0emKBcwBS5RqepTutY7Z4Rnauo7tF8lBHJaoYOc4jY4nndoWHg25vHU78Zt0lQ8aDTJDm2tUOagTXe9QmdvryS9Od3noMg/s320/Logo%20SMAPI%20Remaker%20Vertikal.png';
        }
        pengaturan.logoUrl = finalLogoUrl;

        const sortedKList = ['Semua Kelas', ...Array.from(allKelasSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }))];
        const sortedRList = ['Semua Ruang', ...Array.from(allRuangSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }))];
        const sortedSList = ['Semua Sesi', ...Array.from(allSesiSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }))];

        return {
            success: true,
            totalSiswa: studentsInScope.length,
            totalSeharusnya: studentsInScope.length,
            totalHadir: totalHadir,
            totalTidakHadir: totalTidakHadir,
            siswaHadir: siswaHadir,
            siswaTidakHadir: siswaTidakHadir,
            siswaList: allStudentsList,
            allStudents: allStudentsList,
            availableKelas: sortedKList,
            availableRuang: sortedRList,
            availableSesi: sortedSList,
            mapel: mapelObj,
            pengaturan: pengaturan,
            schoolSettings: pengaturan
        };
    } catch(e) {
        Logger.log('Error getAdministrasiUjianData: ' + e.toString());
        return { success: false, message: e.toString() };
    }
}
function editGuru(rowIdx, data) {
    try {
        const sheet = initDatabaseGuru();
        sheet.getRange(rowIdx, 1, 1, 4).setValues([[data.username, data.mataPelajaran, data.password, data.akses || 'admin']]);
        return { success: true, message: 'Data guru berhasil diubah' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function importGuruBatch(dataArray) {
    try {
        const sheet = initDatabaseGuru();
        if (dataArray && dataArray.length > 0) {
            const startRow = sheet.getLastRow() + 1;
            sheet.getRange(startRow, 1, dataArray.length, dataArray[0].length).setValues(dataArray);
            return { success: true, message: dataArray.length + ' guru berhasil diimport' };
        }
        return { success: false, message: 'Data kosong' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function toggleMapelStatus(rowIdx, newStatus) {
    try {
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_DATABASE_MAPEL);
        const data = sheet.getDataRange().getValues();
        const header = data[0];
        let statusIdx = header.indexOf('Status');
        
        if (statusIdx === -1) {
            statusIdx = sheet.getLastColumn();
            sheet.getRange(1, statusIdx + 1).setValue('Status');
        }

        sheet.getRange(rowIdx, statusIdx + 1).setValue(newStatus);
        
        return { success: true, message: `Status berhasil diubah menjadi ${newStatus}` };
    } catch(e) {
        return { success: false, message: 'Gagal mengubah status ujian: ' + e.toString() };
    }
}

function checkExamStatus(username, mapelNama, mapelKelas, customSheetTujuan) {
    try {
        const cleanUser = (username || '').toString().trim();
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        let sheetTujuan = `Hasil_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
        if (customSheetTujuan) {
            sheetTujuan = customSheetTujuan.toString().trim();
        }
        let sheet = ss.getSheetByName(sheetTujuan);
        if (!sheet) {
            sheet = ss.getSheetByName(`Hasil_${mapelNama}_${mapelKelas}`);
        }
        if (sheet) {
            const data = sheet.getDataRange().getDisplayValues();
            if (data.length > 0) {
                const header = data[0];
                const namaSiswaIdx = header.indexOf('Nama Siswa');
                const statusIdx = header.indexOf('Status Kecurangan');
                
                if (namaSiswaIdx !== -1 && statusIdx !== -1) {
                    for (let i = 1; i < data.length; i++) {
                        if ((data[i][namaSiswaIdx] || '').toString().trim() === cleanUser) {
                            const currentStatus = (data[i][statusIdx] || '').toString().trim();
                            // Jika statusnya 'Normal', blokir login sepenuhnya
                            if (currentStatus === 'Normal') {
                                return { success: false, message: 'Anda sudah menyelesaikan ujian ini.' };
                            } else if (currentStatus !== '') {
                                // Jika statusnya tidak kosong dan bukan Normal (berarti indikasi curang)
                                return { success: false, isCheat: true, message: currentStatus };
                            }
                        }
                    }
                }
            }
        }
        return { success: true };
    } catch(e) {
        return { success: false, message: 'Error mengecek status ujian: ' + e.toString() };
    }
}

function verifyUnlockToken(token, username, mapelNama, mapelKelas, customSheetTujuan) {
    try {
        const scriptProperties = PropertiesService.getScriptProperties();
        const validToken = scriptProperties.getProperty('UNLOCK_TOKEN') || "BUKA123";
        
        if (token.toUpperCase() === validToken.toUpperCase()) {
            // Hapus status curang di spreadsheet agar siswa benar-benar bersih
            if (username && mapelNama && mapelKelas) {
                let sheetTujuan = `Hasil_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
                if (customSheetTujuan) {
                    sheetTujuan = customSheetTujuan;
                }
                const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetTujuan);
                if (sheet) {
                    const data = sheet.getDataRange().getValues();
                    if (data.length > 0) {
                        const header = data[0];
                        const namaSiswaIdx = header.indexOf('Nama Siswa');
                        const statusIdx = header.indexOf('Status Kecurangan');
                        if (namaSiswaIdx !== -1 && statusIdx !== -1) {
                            for (let i = 1; i < data.length; i++) {
                                if (data[i][namaSiswaIdx] === username) {
                                    sheet.getRange(i + 1, statusIdx + 1).setValue('');
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            return { success: true };
        }
        return { success: false, message: 'Token Buka Blokir salah!' };
    } catch (e) {
        return { success: false, message: 'Terjadi kesalahan: ' + e.toString() };
    }
}

function resetSiswaHasil(mapelNama, mapelKelas, sheetTujuan, username) {
    try {
        let sheetName = sheetTujuan || `Hasil_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
        if (!sheet) {
            return { success: false, message: 'Data hasil ujian tidak ditemukan.' };
        }
        
        const data = sheet.getDataRange().getValues();
        if (data.length > 0) {
            const header = data[0];
            const namaSiswaIdx = header.indexOf('Nama Siswa');
            if (namaSiswaIdx !== -1) {
                // Iterasi dari bawah ke atas agar penghapusan baris aman
                for (let i = data.length - 1; i >= 1; i--) {
                    if (data[i][namaSiswaIdx] === username) {
                        sheet.deleteRow(i + 1);
                        return { success: true, message: `Data ujian siswa ${username} berhasil direset.` };
                    }
                }
                return { success: false, message: 'Siswa belum pernah ujian/tidak ditemukan di daftar hasil.' };
            }
        }
        return { success: false, message: 'Format data hasil ujian tidak valid.' };
    } catch(e) {
        return { success: false, message: 'Gagal mereset siswa: ' + e.toString() };
    }
}

function getGlobalSettings() {
    try {
        const scriptProperties = PropertiesService.getScriptProperties();
        return {
            success: true,
            unlockToken: scriptProperties.getProperty('UNLOCK_TOKEN') || "BUKA123"
        };
    } catch (e) {
        return { success: false, message: e.toString() };
    }
}

function saveGlobalSettings(settings) {
    try {
        const scriptProperties = PropertiesService.getScriptProperties();
        if (settings.unlockToken) {
            scriptProperties.setProperty('UNLOCK_TOKEN', settings.unlockToken);
        }
        return { success: true, message: 'Pengaturan berhasil disimpan!' };
    } catch(e) {
        return { success: false, message: 'Gagal menyimpan pengaturan: ' + e.toString() };
    }
}

function submitJawaban(data) {
    try {
        Logger.log(`Submit jawaban untuk: ${data.namaSiswa}`);
        
        let sheetTujuan = SHEET_NAME;
        if (data.sheetTujuan) {
            sheetTujuan = data.sheetTujuan;
        } else if (data.mapelNama && data.mapelKelas) {
            sheetTujuan = `Hasil_${data.mapelNama}_${data.mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
        }

        let sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetTujuan);
        const timestamp = new Date();

        if (!sheet) {
            sheet = SpreadsheetApp.openById(SPREADSHEET_ID).insertSheet(sheetTujuan);
        }

        // CEK DATA LAMA: Cari baris untuk diupdate jika siswa sudah pernah submit
        const existingData = sheet.getDataRange().getValues();
        let updateRowIndex = -1;
        for (let i = 1; i < existingData.length; i++) {
            if (existingData[i][1] === data.namaSiswa) {
                updateRowIndex = i + 1; // +1 karena getValues index mulai 0, baris Spreadsheet mulai 1
                break;
            }
        }

        // Pindahkan configMap ke atas agar bisa digunakan untuk memfilter kunci jawaban
        const configMap = parseKonfigurasiSoalMap(data.konfigurasiSoal);

        // Get Kunci Jawaban
        let kunciJawabanArray = [];
        let soalKeyMap = null;
        let soalTipeMap = {};
        let totalPG = (data.jumlahPG !== undefined && data.jumlahPG !== null && data.jumlahPG !== '') ? parseInt(data.jumlahPG) : TOTAL_SOAL_PG;
        let totalEssay = (data.jumlahEssay !== undefined && data.jumlahEssay !== null && data.jumlahEssay !== '') ? parseInt(data.jumlahEssay) : TOTAL_SOAL_ESSAY;
        if (isNaN(totalPG)) totalPG = TOTAL_SOAL_PG;
        if (isNaN(totalEssay)) totalEssay = TOTAL_SOAL_ESSAY;

        if (data.kunciJawaban && data.kunciJawaban.replace(/,/g, '').trim() !== '') {
            kunciJawabanArray = data.kunciJawaban.split(',').map(k => k.trim().toUpperCase());
        } else if (data.mapelNama && data.mapelKelas) {
            // Jika kunci tidak dikirim (karena disembunyikan untuk Soal Satuan), ambil langsung dari sheet Soal
            const soalSheetName = `Soal_${data.mapelNama}_${data.mapelKelas}`;
            const soalSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(soalSheetName);
            if (soalSheet) {
                const soalData = soalSheet.getDataRange().getValues();
                const headers = soalData[0] || [];
                const tipeIdx = headers.indexOf('Tipe');
                const kunciIdx = headers.indexOf('Kunci Jawaban');
                if (kunciIdx !== -1) {
                    soalKeyMap = {};
                    for (let r = 1; r < soalData.length; r++) {
                        if (soalData[r][0]) { // Pastikan baris memiliki No Soal
                            const noSoal = parseInt(soalData[r][0]);
                            if (!isNaN(noSoal)) {
                                const sheetTipe = tipeIdx !== -1 && soalData[r][tipeIdx] ? soalData[r][tipeIdx].toString().trim().toUpperCase() : '';
                                if (sheetTipe) {
                                    soalTipeMap[noSoal] = sheetTipe;
                                }
                                const hasConfig = data.konfigurasiSoal && data.konfigurasiSoal.trim() !== '';
                                const tipeSoal = configMap[noSoal] || sheetTipe || (hasConfig ? 'PG' : (noSoal > totalPG ? 'ESSAY' : 'PG'));
                                // Hanya ambil kunci untuk soal Pilihan Ganda / Bukan Essay
                                if (tipeSoal !== 'ESSAY' && tipeSoal !== 'ES') {
                                    soalKeyMap[noSoal] = soalData[r][kunciIdx].toString().trim().toUpperCase();
                                }
                            }
                        }
                    }
                } else {
                    kunciJawabanArray = Object.values(KUNCI_JAWABAN);
                }
            } else {
                kunciJawabanArray = Object.values(KUNCI_JAWABAN);
            }
        } else {
            kunciJawabanArray = Object.values(KUNCI_JAWABAN);
        }

        // Hitung skor hanya untuk Pilihan Ganda (menggunakan evaluator terpusat)
        let totalPoinDiperoleh = 0;
        let benarUtuh = 0;
        let salah = 0;
        let kosong = 0;

        const jawabanSiswa = data.jawabanDetail || [];

        const totalSoal = totalPG + totalEssay;
        let actualGradesCount = 0;
        let gradedAnswers = [];
        let essayAnswers = [];
        let keyIndex = 0;

        for (let soal = 1; soal <= totalSoal; soal++) {
            const jawabanSiswaSoal = jawabanSiswa[soal - 1];
            const hasConfig = data.konfigurasiSoal && data.konfigurasiSoal.trim() !== '';
            const tipeSoal = configMap[soal] || soalTipeMap[soal] || (hasConfig ? 'PG' : (soal > totalPG ? 'ESSAY' : 'PG'));

            if (tipeSoal === 'ESSAY' || tipeSoal === 'ES') {
                essayAnswers.push(jawabanSiswaSoal || '-');
            } else {
                actualGradesCount++;
                gradedAnswers.push(jawabanSiswaSoal || '-');

                const kunci = soalKeyMap ? soalKeyMap[soal] : kunciJawabanArray[keyIndex++];
                const resEval = evaluateQuestionAnswer(tipeSoal, kunci, jawabanSiswaSoal, false);
                totalPoinDiperoleh += resEval.points;
                benarUtuh += resEval.benarUtuh;
                salah += resEval.salah;
                kosong += resEval.kosong;
            }
        }

        // Nilai akhir PG (100%) didasarkan pada proporsi jawaban benar dari actualGradesCount
        const pembagiNilai = actualGradesCount > 0 ? actualGradesCount : (totalPG > 0 ? totalPG : 1);
        const nilaiAkhir = (totalPoinDiperoleh / pembagiNilai) * 100;
        const nilaiAkhirBulat = Math.round(nilaiAkhir * 100) / 100;

        // Buat header jika sheet kosong
        if (sheet.getLastRow() === 0) {
            const header = [
                'Submission Time', 'Nama Siswa', 'Total Points', 'Percent', 'Times Submitted',
                'Jumlah Benar PG', 'Jumlah Salah PG', 'Jumlah Kosong PG', 'Nilai Akhir PG', 'Status Kecurangan'
            ];
            const configMap = parseKonfigurasiSoalMap(data.konfigurasiSoal);
            for (let i = 1; i <= totalPG; i++) {
                const tipe = configMap[i] || 'PG';
                header.push(`${tipe} ${i}`);
            }
            if (data.tipePenilaian && data.tipePenilaian.startsWith('Gabungan')) {
                header.push('Nilai Essay', 'Nilai Total (Gabungan)');
            }
            for (let i = 1; i <= totalEssay; i++) {
                header.push(`Essay ${i}`);
            }
            sheet.appendRow(header);
        }

        // Siapkan data
        const rowData = [
            timestamp,
            data.namaSiswa,
            totalPoinDiperoleh, // Total Points
            nilaiAkhirBulat,// Percent
            1,              // Times Submitted
            benarUtuh,
            salah,
            kosong,
            nilaiAkhirBulat,
            data.statusKecurangan || 'Normal'
        ];

        // Pad arrays with '-' if they fall short of totalPG or totalEssay columns
        while(gradedAnswers.length < totalPG) gradedAnswers.push('-');
        while(essayAnswers.length < totalEssay) essayAnswers.push('-');

        for (let i = 0; i < totalPG; i++) {
            rowData.push(gradedAnswers[i]);
        }

        if (data.tipePenilaian && data.tipePenilaian.startsWith('Gabungan')) {
            const parts = data.tipePenilaian.split(':');
            const bobotPG = parseInt(parts[1]) || 70;
            const bobotEssay = parseInt(parts[2]) || 30;
            
            // Formula otomatis: = (Nilai Akhir PG * BobotPG%) + (Nilai Essay * BobotEssay%)
            // Nilai Akhir PG berada di kolom 9 (I)
            const formula = `= (INDIRECT(ADDRESS(ROW(), 9)) * ${bobotPG / 100}) + (INDIRECT(ADDRESS(ROW(), COLUMN()-1)) * ${bobotEssay / 100})`;
            
            rowData.push(''); // Kolom Nilai Essay (kosong untuk diisi manual)
            rowData.push(formula); // Kolom Nilai Total (formula)
        }

        for (let i = 0; i < totalEssay; i++) {
            rowData.push(essayAnswers[i]);
        }

        if (updateRowIndex !== -1) {
            // Update baris yang sudah ada
            sheet.getRange(updateRowIndex, 1, 1, rowData.length).setValues([rowData]);
        } else {
            // Tambahkan baris baru
            sheet.appendRow(rowData);
        }

        // Simpan log kamera & fokus di kolom paling kanan (opsional, tidak menggeser kolom jawaban/nilai)
        if (data.cameraTelemetry && data.cameraTelemetry.toString().trim() !== '') {
            try {
                const targetRow = updateRowIndex !== -1 ? updateRowIndex : sheet.getLastRow();
                const lastCol = Math.max(1, sheet.getLastColumn());
                const curHdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim());
                let camColIdx = curHdr.indexOf('Status Kamera & Fokus') + 1;
                if (camColIdx <= 0) {
                    camColIdx = lastCol + 1;
                    sheet.getRange(1, camColIdx).setValue('Status Kamera & Fokus');
                }
                sheet.getRange(targetRow, camColIdx).setValue(data.cameraTelemetry.toString().trim().substring(0, 500));
            } catch (camErr) {
                Logger.log('Gagal menulis log kamera & fokus (diabaikan): ' + camErr.toString());
            }
        }
        
        logActivity(data.namaSiswa, "Selesai Ujian");
        Logger.log(`Data tersimpan: ${totalPoinDiperoleh} benar, nilai PG: ${nilaiAkhirBulat}`);

        const tampilkanNilai = (data.tampilkanNilai !== undefined && data.tampilkanNilai !== '') ? data.tampilkanNilai : 'Ya';

        return {
            success: true,
            benar: totalPoinDiperoleh,
            salah: salah,
            kosong: kosong,
            totalNilai: nilaiAkhirBulat, // Untuk kompatibilitas frontend jika diperlukan
            nilaiAkhir: nilaiAkhirBulat,
            tampilkanNilai: tampilkanNilai
        };

    } catch (error) {
        Logger.log(`Error: ${error.toString()}`);
        return { success: false, message: error.toString() };
    }
}


function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getRekapNilaiKelas(kelasTarget) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        
        // 1. Ambil nama-nama siswa di kelas target
        const sheetSiswa = ss.getSheetByName(SHEET_DATABASE_SISWA);
        if (!sheetSiswa) return { success: false, message: 'DatabaseSiswa tidak ditemukan.' };
        const dataSiswa = sheetSiswa.getDataRange().getValues();
        let listSiswa = [];
        for (let i = 1; i < dataSiswa.length; i++) {
            if (dataSiswa[i][0] === kelasTarget && dataSiswa[i][1]) {
                listSiswa.push(dataSiswa[i][1].toString().trim());
            }
        }
        
        if (listSiswa.length === 0) {
            return { success: false, message: 'Tidak ada siswa terdaftar untuk kelas ini di DatabaseSiswa.' };
        }

        // 2. Ambil mapel yang diujikan untuk kelas ini
        const sheetMapel = ss.getSheetByName(SHEET_DATABASE_MAPEL);
        const dataMapel = sheetMapel.getDataRange().getValues();
        let listMapel = []; // [{nama: 'B.Indo', kelasStr: 'X'}]
        let mapelColumns = [];

        for (let i = 1; i < dataMapel.length; i++) {
            const mNama = dataMapel[i][0];
            const mKelas = dataMapel[i][1];
            if (!mNama || !mKelas) continue;
            
            // Logika pencocokan kelas
            let isMatch = false;
            const mKelasStr = mKelas.toString().trim();
            if (mKelasStr === kelasTarget) isMatch = true;
            else if (mKelasStr.toLowerCase() === 'semua') isMatch = true;
            else {
                const kList = mKelasStr.split(',').map(k => k.trim());
                if (kList.includes(kelasTarget)) isMatch = true;
                else {
                    // Partial match jika perlu (misal: kelas="XII MIPA", mapel="XII")
                    if (kelasTarget.includes(mKelasStr) || mKelasStr.includes(kelasTarget)) {
                        isMatch = true;
                    }
                }
            }
            if (isMatch) {
                listMapel.push({ nama: mNama, kelas: mKelasStr });
                if (!mapelColumns.includes(mNama)) mapelColumns.push(mNama);
            }
        }

        if (mapelColumns.length === 0) {
            return { success: false, message: 'Tidak ada mata pelajaran terdaftar untuk kelas ini.' };
        }

        // 3. Bangun struktur rekap
        let rekap = {};
        listSiswa.forEach(nama => { rekap[nama] = {}; });

        // 4. Ambil data dari sheet Hasil masing-masing mapel
        listMapel.forEach(m => {
            let sheetTujuan = m.sheetTujuan;
            if (!sheetTujuan) {
                sheetTujuan = `Hasil_${m.nama}_${m.kelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
            }
            let sheetHasil = ss.getSheetByName(sheetTujuan);
            if (!sheetHasil) {
                sheetHasil = ss.getSheetByName(`Hasil_${m.nama}_${m.kelas}`);
            }
            if (sheetHasil) {
                const dataHasil = sheetHasil.getDataRange().getValues();
                if (dataHasil.length > 1) {
                    const header = dataHasil[0];
                    let idxNama = header.indexOf('Nama Siswa');
                    if (idxNama === -1) idxNama = header.indexOf('Nama Lengkap');
                    if (idxNama === -1) idxNama = header.indexOf('Nama');
                    if (idxNama === -1) idxNama = header.findIndex(h => h && h.toString().toLowerCase().includes('nama'));
                    
                    let idxNilai = header.indexOf('Nilai Total (Gabungan)');
                    if (idxNilai === -1) idxNilai = header.indexOf('Nilai Akhir PG');
                    if (idxNilai === -1) idxNilai = header.indexOf('Total Points');
                    if (idxNilai === -1) idxNilai = header.indexOf('Nilai Akhir');
                    if (idxNilai === -1) idxNilai = header.indexOf('Score');
                    if (idxNilai === -1) idxNilai = header.indexOf('Skor');
                    if (idxNilai === -1 && header.length > 5) idxNilai = 5;

                    if (idxNama !== -1 && idxNilai !== -1) {
                        for (let i = 1; i < dataHasil.length; i++) {
                            const namaPeserta = dataHasil[i][idxNama];
                            let nilaiPeserta = dataHasil[i][idxNilai];
                            if (typeof nilaiPeserta === 'string' && nilaiPeserta.includes('/')) {
                                nilaiPeserta = nilaiPeserta.split('/')[0].trim();
                            }
                            if (namaPeserta && rekap[namaPeserta.toString().trim()] !== undefined) {
                                // Jika dikerjakan lebih dari 1 kali, kita ambil yang pertama atau terakhir. (Kita ambil yg ada nilainya)
                                rekap[namaPeserta.toString().trim()][m.nama] = nilaiPeserta;
                            }
                        }
                    }
                }
            }
        });

        // 5. Rangkai menjadi Array of Arrays untuk tabel HTML
        const headerTable = ['Nama', 'Kelas', ...mapelColumns];
        const rowsTable = [];
        
        listSiswa.sort((a, b) => a.localeCompare(b)); // Urut alfabetis
        
        listSiswa.forEach(nama => {
            const row = [nama, kelasTarget];
            mapelColumns.forEach(mapelName => {
                const nilai = rekap[nama][mapelName];
                row.push(nilai !== undefined && nilai !== '' ? nilai : '-');
            });
            rowsTable.push(row);
        });

        return {
            success: true,
            header: headerTable,
            rows: rowsTable
        };

    } catch (e) {
        return { success: false, message: 'Gagal merangkum nilai: ' + e.toString() };
    }
}

function updateAndGetActiveUsers(namaSiswa, mapelNama, mapelKelas) {
    try {
        const cache = CacheService.getScriptCache();
        const cacheKey = `active_users_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_]/g, '');
        let activeUsersStr = cache.get(cacheKey);
        let activeUsers = {};
        
        if (activeUsersStr) {
            try {
                activeUsers = JSON.parse(activeUsersStr);
            } catch (e) {}
        }
        
        const now = new Date().getTime();
        
        // Perbarui pengguna saat ini
        if (namaSiswa) {
            activeUsers[namaSiswa] = now;
        }
        
        // Hapus pengguna yang sudah tidak aktif (lebih dari 2 menit / 120000ms)
        let activeList = [];
        for (let user in activeUsers) {
            if (now - activeUsers[user] < 120000) {
                activeList.push(user);
            } else {
                delete activeUsers[user];
            }
        }
        
        // Simpan kembali
        cache.put(cacheKey, JSON.stringify(activeUsers), 300); // 5 menit
        
        return { success: true, data: activeList };
    } catch (e) {
        return { success: false, data: [] };
    }
}

const SHEET_DATABASE_GURU = 'DatabaseGuru';

function initDatabaseGuru(ssOverride) {
    const ss = ssOverride || SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_DATABASE_GURU);
    if (!sheet) {
        sheet = ss.insertSheet(SHEET_DATABASE_GURU);
        sheet.appendRow(['Username', 'Mata Pelajaran', 'Password', 'Akses']);
    } else {
        let header = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getDisplayValues()[0];
        if (header.indexOf('Akses') === -1) {
            sheet.getRange(1, Math.max(1, sheet.getLastColumn()) + 1).setValue('Akses');
        }
    }
    return sheet;
}

function getDatabaseGuruFull(ssOverride) {
    try {
        const dbSheet = initDatabaseGuru(ssOverride);
        const dbData = dbSheet.getDataRange().getDisplayValues();
        let listGuru = [];
        for(let i=1; i<dbData.length; i++) {
             const username = (dbData[i][0] || '').toString().trim();
             if(username) {
                  listGuru.push({
                      id: i + 1,
                      username: username,
                      mataPelajaran: (dbData[i][1] || '').toString().trim(),
                      password: (dbData[i][2] || '').toString().trim(),
                      akses: (dbData[i][3] || '').toString().trim() || 'admin'
                  });
             }
        }
        return {success: true, data: listGuru};
    } catch(e) {
        return {success: false, message: e.toString()};
    }
}

function deleteGuru(rowIndices) {
    try {
        const sheet = initDatabaseGuru();
        rowIndices.sort((a, b) => b - a);
        rowIndices.forEach(rowIdx => {
            sheet.deleteRow(rowIdx);
        });
        return { success: true, message: 'Berhasil menghapus guru.' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function addGuru(data) {
    try {
        const sheet = initDatabaseGuru();
        sheet.appendRow([
            data.username,
            data.mataPelajaran,
            data.password,
            data.akses || 'admin'
        ]);
        return { success: true, message: 'Guru berhasil ditambahkan' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

const SHEET_LOG_AKTIFITAS = 'LogAktifitas';

function initLogAktifitas() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_LOG_AKTIFITAS);
    if (!sheet) {
        sheet = ss.insertSheet(SHEET_LOG_AKTIFITAS);
        sheet.appendRow(['Timestamp', 'Username', 'Aksi']);
    }
    return sheet;
}

function logActivity(username, aksi) {
    try {
        const sheet = initLogAktifitas();
        sheet.appendRow([new Date(), username, aksi]);
        return true;
    } catch (e) {
        return false;
    }
}

function getDashboardStats() {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        
        let totalSiswa = 0;
        let totalKelas = 0;
        let dataSiswa = [];
        let siswaMenuIdx = 4;
        const sheetSiswa = initDatabaseSiswa();
        if (sheetSiswa) {
            dataSiswa = sheetSiswa.getDataRange().getValues();
            totalSiswa = Math.max(0, dataSiswa.length - 1);
            const headerSiswa = dataSiswa[0] || [];
            if (headerSiswa.indexOf('Menu') !== -1) siswaMenuIdx = headerSiswa.indexOf('Menu');
            
            // Get unique classes
            const classes = new Set();
            for (let i = 1; i < dataSiswa.length; i++) {
                if (dataSiswa[i][0]) classes.add(dataSiswa[i][0].toString().trim());
            }
            totalKelas = classes.size;
        }
        
        let totalGuru = 0;
        const sheetGuru = initDatabaseGuru();
        if (sheetGuru) {
            totalGuru = Math.max(0, sheetGuru.getLastRow() - 1);
        }
        
        let totalMapel = 0;
        let dataMapel = [];
        const sheetMapel = initDatabaseMapel();
        if (sheetMapel) {
            dataMapel = sheetMapel.getDataRange().getValues();
            totalMapel = Math.max(0, sheetMapel.getLastRow() - 1);
        }
        
        let logs = [];
        const sheetLog = initLogAktifitas();
        if (sheetLog) {
            const dataLog = sheetLog.getDataRange().getValues();
            // Ambil maksimal 20 log terakhir
            const startIdx = Math.max(1, dataLog.length - 20);
            for (let i = dataLog.length - 1; i >= startIdx; i--) {
                const ts = dataLog[i][0];
                logs.push({
                    timestamp: ts instanceof Date ? ts.getTime() : ts,
                    username: dataLog[i][1],
                    aksi: dataLog[i][2]
                });
            }
        }
        
        // ================= MONITOR MAPEL AKTIF REAL-TIME =================
        let activeExams = [];
        if (dataMapel && dataMapel.length > 1) {
            const headerMapel = dataMapel[0] || [];
            const statusIdx = headerMapel.indexOf('Status');
            const sheetTujuanIdx = headerMapel.indexOf('Sheet Tujuan');
            const menuUjianIdx = headerMapel.indexOf('Menu Ujian');
            const cache = CacheService.getScriptCache();
            const now = new Date().getTime();
            
            for (let i = 1; i < dataMapel.length; i++) {
                const namaMapel = (dataMapel[i][0] || '').toString().trim();
                const kelasMapel = (dataMapel[i][1] || '').toString().trim();
                if (!namaMapel) continue;
                
                const statusVal = statusIdx !== -1 ? (dataMapel[i][statusIdx] || '').toString().trim().toLowerCase() : '';
                if (statusVal === 'aktif') {
                    let sheetTujuan = sheetTujuanIdx !== -1 && dataMapel[i][sheetTujuanIdx] ? dataMapel[i][sheetTujuanIdx].toString().trim() : `Hasil_${namaMapel}_${kelasMapel}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
                    const menuUjian = menuUjianIdx !== -1 && dataMapel[i][menuUjianIdx] ? dataMapel[i][menuUjianIdx].toString().trim() : '';
                    const menuArr = menuUjian ? menuUjian.split(',').map(m => m.trim().toUpperCase()).filter(m => m !== '' && m !== 'SEMUA' && m !== 'ALL' && m !== 'SEMUA MENU') : [];
                    
                    // 1. Kumpulkan siswa target berdasarkan Kelas DAN Menu Ujian (ringan: hanya Set nama)
                    let targetSiswaSet = new Set();
                    const km = (kelasMapel || '').toString().trim();
                    for (let j = 1; j < dataSiswa.length; j++) {
                        const uk = (dataSiswa[j][0] || '').toString().trim();
                        const namaS = (dataSiswa[j][1] || '').toString().trim();
                        if (!uk || !namaS) continue;
                        
                        let isClassMatch = false;
                        if (!km || km.toLowerCase() === 'semua' || km.toLowerCase() === 'semua kelas' || uk === km) {
                            isClassMatch = true;
                        } else {
                            const kmArr = km.split(',').map(k => k.trim()).filter(k => k !== '');
                            for (let k of kmArr) {
                                if (uk.toLowerCase() === k.toLowerCase()) {
                                    isClassMatch = true;
                                    break;
                                }
                                try {
                                    const regex = new RegExp('\\b' + k + '\\b', 'i');
                                    if (regex.test(uk)) {
                                        isClassMatch = true;
                                        break;
                                    }
                                } catch(e) {
                                    if (uk.toLowerCase().includes(k.toLowerCase())) {
                                        isClassMatch = true;
                                        break;
                                    }
                                }
                            }
                        }
                        if (!isClassMatch) continue;

                        if (menuArr.length > 0) {
                            const userMenu = (dataSiswa[j][siswaMenuIdx] || '').toString().trim().toUpperCase();
                            if (!menuArr.includes(userMenu)) {
                                continue;
                            }
                        }

                        targetSiswaSet.add(namaS.toLowerCase().replace(/\s+/g, ' '));
                    }
                    
                    const totalTarget = targetSiswaSet.size;
                    
                    // 2. Ambil siswa yang sudah selesai (hanya baca kolom header + kolom Nama Siswa agar ringan)
                    let sheetHasil = ss.getSheetByName(sheetTujuan);
                    if (!sheetHasil) {
                        sheetHasil = ss.getSheetByName(`Hasil_${namaMapel}_${kelasMapel}`);
                    }
                    
                    let selesaiSiswaSet = new Set();
                    if (sheetHasil && sheetHasil.getLastRow() > 1) {
                        const lastRowH = sheetHasil.getLastRow();
                        const lastColH = Math.max(1, sheetHasil.getLastColumn());
                        const headerHasil = sheetHasil.getRange(1, 1, 1, lastColH).getValues()[0] || [];
                        let idxNama = headerHasil.indexOf('Nama Siswa');
                        if (idxNama === -1) idxNama = headerHasil.indexOf('Nama Lengkap');
                        if (idxNama === -1) idxNama = headerHasil.indexOf('Nama');
                        if (idxNama === -1) idxNama = 1;
                        
                        const namaColValues = sheetHasil.getRange(2, idxNama + 1, lastRowH - 1, 1).getValues();
                        for (let r = 0; r < namaColValues.length; r++) {
                            const ns = (namaColValues[r][0] || '').toString().trim();
                            if (!ns) continue;
                            const normNs = ns.toLowerCase().replace(/\s+/g, ' ');
                            if (targetSiswaSet.has(normNs)) {
                                selesaiSiswaSet.add(normNs);
                            }
                        }
                    }
                    
                    // 3. Ambil siswa yang sedang mengerjakan (dari Cache heartbeat) & cocokkan dengan targetSiswaSet
                    let sedangSiswaSet = new Set();
                    const cacheKey = `active_users_${namaMapel}_${kelasMapel}`.replace(/[^a-zA-Z0-9_]/g, '');
                    const activeUsersStr = cache.get(cacheKey);
                    if (activeUsersStr) {
                        try {
                            const activeUsers = JSON.parse(activeUsersStr);
                            for (let user in activeUsers) {
                                const normU = user.toString().trim().toLowerCase().replace(/\s+/g, ' ');
                                if (now - activeUsers[user] < 120000 && targetSiswaSet.has(normU) && !selesaiSiswaSet.has(normU)) {
                                    sedangSiswaSet.add(normU);
                                }
                            }
                        } catch(e) {}
                    }

                    const selesaiCount = selesaiSiswaSet.size;
                    const sedangCount = sedangSiswaSet.size;
                    const belumCount = Math.max(0, totalTarget - selesaiCount - sedangCount);
                    const persentase = totalTarget > 0 ? Math.min(100, Math.round((selesaiCount / totalTarget) * 100)) : 0;
                    
                    activeExams.push({
                        nama: namaMapel,
                        kelas: kelasMapel,
                        menu: menuUjian,
                        label: menuUjian ? `${namaMapel} (${kelasMapel} • Menu ${menuUjian})` : `${namaMapel} (${kelasMapel})`,
                        totalTarget: totalTarget,
                        sedang: sedangCount,
                        selesai: selesaiCount,
                        belum: belumCount,
                        persentase: persentase
                    });
                }
            }
        }
        
        return { 
            success: true, 
            data: {
                totalSiswa,
                totalGuru,
                totalMapel,
                totalKelas,
                logs,
                activeExams
            }
        };
    } catch (e) {
        return { success: false, message: e.toString() };
    }
}

function updateLinkFotoSiswa(rowIdx, linkFoto) {
    try {
        const sheet = initDatabaseSiswa();
        sheet.getRange(rowIdx, 4).setValue(linkFoto);
        return { success: true, message: 'Link foto berhasil disimpan' };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

// ==================== FUNGSI EXPORT SPREADSHEET ====================
function getSpreadsheetUrl(sheetName) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        let url = ss.getUrl();
        if (sheetName) {
            let sheet = ss.getSheetByName(sheetName);
            if (!sheet) {
                // Coba format alternatif
                const parts = sheetName.split('_');
                if (parts.length >= 3) {
                    const altName = `Hasil_${parts[1]}_${parts[2]}`;
                    sheet = ss.getSheetByName(altName);
                }
            }
            if (sheet) {
                url += "#gid=" + sheet.getSheetId();
            }
        }
        return { success: true, url: url };
    } catch (e) {
        return { success: false, message: e.toString() };
    }
}

// ==================== FUNGSI TOKEN DIHAPUS (MANUAL) ====================



function simpanNilaiEssay(mapelNama, mapelKelas, sheetTujuanOverride, namaSiswa, nilaiEssayInput) {
    try {
        let sheetTujuan = sheetTujuanOverride;
        if (!sheetTujuan) {
            sheetTujuan = `Hasil_${mapelNama}_${mapelKelas}`.replace(/[^a-zA-Z0-9_\- ]/g, '').substring(0, 100);
        }
        let sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetTujuan);
        
        if (!sheet) {
            sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(`Hasil_${mapelNama}_${mapelKelas}`);
        }
        if (!sheet) return { success: false, message: 'Sheet hasil tidak ditemukan.' };

        const data = sheet.getDataRange().getValues();
        const header = data[0];
        
        let idxNama = header.findIndex(h => h && h.toString().toLowerCase().includes('nama'));
        let idxNilaiEssay = header.indexOf('Nilai Essay');

        if (idxNama === -1 || idxNilaiEssay === -1) {
            return { success: false, message: 'Kolom Nama atau Nilai Essay tidak ditemukan di Sheet Hasil. Pastikan ini adalah tipe Gabungan.' };
        }

        let targetRow = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][idxNama] === namaSiswa) {
                targetRow = i + 1; // 1-based index
                break;
            }
        }

        if (targetRow === -1) {
            return { success: false, message: 'Data siswa tidak ditemukan di sheet.' };
        }

        // Tulis nilai ke cellA
        sheet.getRange(targetRow, idxNilaiEssay + 1).setValue(parseFloat(nilaiEssayInput));
        
        // Eksekusi semua formula
        SpreadsheetApp.flush();
        
        // Ambil ulang row untuk mendapatkan nilai yang sudah terevaluasi (termasuk Nilai Total)
        const rawUpdatedRowData = sheet.getRange(targetRow, 1, 1, sheet.getLastColumn()).getValues()[0];
        const updatedRowData = rawUpdatedRowData.map(cell => (cell instanceof Date) ? cell.getTime() : cell);

        return { success: true, updatedRow: updatedRowData };
    } catch (e) {
        return { success: false, message: 'Gagal menyimpan nilai essay: ' + e.toString() };
    }
}

// ==================== API RPC UNTUK GITHUB PAGES / HOSTING EKSTERNAL ====================
function getAllowedRpcHandlers() {
    return {
        getPengaturan: getPengaturan,
        savePengaturan: savePengaturan,
        getDatabaseSiswa: getDatabaseSiswa,
        getLoginBootstrapData: getLoginBootstrapData,
        getDatabaseMapel: getDatabaseMapel,
        recalculateHasilMapel: recalculateHasilMapel,
        getAnalisisHasil: getAnalisisHasil,
        saveMapelData: saveMapelData,
        validateLogin: validateLogin,
        getDatabaseSiswaFull: getDatabaseSiswaFull,
        deleteMapel: deleteMapel,
        deleteSiswa: deleteSiswa,
        addMapel: addMapel,
        refreshAllMapelTokens: refreshAllMapelTokens,
        getDaftarSoal: getDaftarSoal,
        simpanSoal: simpanSoal,
        importSoalBatch: importSoalBatch,
        hapusSoal: hapusSoal,
        getSoalUjian: getSoalUjian,
        addSiswa: addSiswa,
        importSiswaBatch: importSiswaBatch,
        editSiswa: editSiswa,
        assignRuangSesiSiswa: assignRuangSesiSiswa,
        getAdministrasiFilterOptions: getAdministrasiFilterOptions,
        getAdministrasiUjianData: getAdministrasiUjianData,
        editGuru: editGuru,
        importGuruBatch: importGuruBatch,
        toggleMapelStatus: toggleMapelStatus,
        checkExamStatus: checkExamStatus,
        verifyUnlockToken: verifyUnlockToken,
        resetSiswaHasil: resetSiswaHasil,
        getGlobalSettings: getGlobalSettings,
        saveGlobalSettings: saveGlobalSettings,
        submitJawaban: submitJawaban,
        getRekapNilaiKelas: getRekapNilaiKelas,
        updateAndGetActiveUsers: updateAndGetActiveUsers,
        getDatabaseGuruFull: getDatabaseGuruFull,
        deleteGuru: deleteGuru,
        addGuru: addGuru,
        logActivity: logActivity,
        getDashboardStats: getDashboardStats,
        updateLinkFotoSiswa: updateLinkFotoSiswa,
        getSpreadsheetUrl: getSpreadsheetUrl,
        simpanNilaiEssay: simpanNilaiEssay
    };
}

function executeRpcCall(fnName, args) {
    try {
        const handlers = getAllowedRpcHandlers();
        if (!fnName || !Object.prototype.hasOwnProperty.call(handlers, fnName) || typeof handlers[fnName] !== 'function') {
            return { ok: false, error: 'Fungsi RPC tidak diizinkan atau tidak ditemukan: ' + (fnName || '') };
        }
        const safeArgs = Array.isArray(args) ? args : [];
        const result = handlers[fnName].apply(null, safeArgs);
        return { ok: true, result: result };
    } catch (e) {
        Logger.log('RPC Error [' + fnName + ']: ' + e.toString());
        return { ok: false, error: e && e.message ? e.message : e.toString() };
    }
}

function createJsonResponse(obj, callbackParam) {
    const jsonText = JSON.stringify(obj);
    const cb = callbackParam ? callbackParam.toString().trim() : '';
    if (cb && /^[a-zA-Z_$][a-zA-Z0-9_.$]*$/.test(cb)) {
        return ContentService
            .createTextOutput(cb + '(' + jsonText + ');')
            .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService
        .createTextOutput(jsonText)
        .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
    try {
        const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
        if (!raw) {
            return createJsonResponse({ ok: false, error: 'Body POST kosong.' });
        }
        const payload = JSON.parse(raw);
        if (payload && payload.action) {
            return createJsonResponse(executeRpcCall(payload.action, payload.args || []));
        }
        if (payload && payload.namaSiswa && Array.isArray(payload.jawabanDetail)) {
            const directRes = submitJawaban(payload);
            return createJsonResponse({ ok: true, result: directRes });
        }
        return createJsonResponse({ ok: false, error: 'Payload RPC tidak dikenali.' });
    } catch (err) {
        Logger.log('doPost error: ' + err.toString());
        return createJsonResponse({ ok: false, error: err && err.message ? err.message : err.toString() });
    }
}