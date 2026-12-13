// ============================================================================
// BACKEND SISTEM INFORMASI RT 01 RW 04 DUSUN II - DESA PEGANDEKAN
// Kecamatan Kemangkon, Kabupaten Purbalingga
// ============================================================================
// Cara Pemasangan:
// 1. Hapus SEMUA isi di file Kode.gs pada editor Apps Script (Ctrl+A -> Delete).
// 2. Tempel seluruh kode di bawah ini, lalu tekan Simpan (Ctrl+S).
// 3. Pilih fungsi "setupDatabase" di toolbar atas -> Klik "Jalankan" (Run).
// 4. Klik "Terapkan" (Deploy) -> "Kelola deployment" -> Edit (ikon pensil) ->
//    Versi: "Versi baru" -> Klik "Terapkan".
// ============================================================================

const FOLDER_DRIVE_NAME = 'Portal_RT01_RW04_Pegandekan_Files';

const SHEETS_SCHEMA = {
  Settings: ['key', 'value'],
  Officials: ['id', 'order', 'group', 'roleTitle', 'name', 'phone', 'period', 'bio', 'photoUrl'],
  Users: ['id', 'nik', 'password', 'name', 'birthPlaceDate', 'gender', 'religion', 'job', 'phone', 'email', 'address', 'kkNumber', 'houseBlock', 'role', 'status', 'createdAt'],
  Announcements: ['id', 'title', 'category', 'content', 'status', 'publishAt'],
  Activities: ['id', 'title', 'date', 'time', 'location', 'category', 'description', 'status'],
  Gallery: ['id', 'title', 'category', 'mediaType', 'storage', 'date', 'imageUrl', 'description'],
  Ronda: ['id', 'date', 'shift', 'groupName', 'members', 'location', 'status'],
  Assets: ['id', 'code', 'name', 'category', 'quantity', 'available', 'condition', 'acquisitionYear', 'estimatedValue', 'location', 'description', 'rules', 'status'],
  Borrowings: ['id', 'letterNumber', 'userId', 'userName', 'nik', 'phone', 'address', 'assetId', 'assetName', 'startDate', 'endDate', 'quantity', 'purpose', 'status', 'reviewNote', 'createdAt'],
  Letters: ['id', 'userId', 'userName', 'nik', 'kkNumber', 'birthPlaceDate', 'gender', 'religion', 'job', 'address', 'type', 'purpose', 'status', 'letterNumber', 'note', 'driveUrl', 'createdAt', 'requiresTreasurer', 'secretarySignature', 'treasurerSignature', 'chairmanSignature'],
  Feedback: ['id', 'letterNumber', 'userId', 'userName', 'nik', 'address', 'category', 'title', 'message', 'status', 'reply', 'createdAt'],
  SOS: ['id', 'userId', 'name', 'phone', 'location', 'message', 'status', 'note', 'createdAt'],
  Documents: ['id', 'userId', 'userName', 'name', 'type', 'mimeType', 'note', 'status', 'url', 'createdAt'],
  Dues: ['id', 'userId', 'name', 'month', 'year', 'amount', 'status', 'paidAt', 'method'],
  Finance: ['id', 'type', 'category', 'description', 'amount', 'date', 'method', 'reference'],
  Plans: ['id', 'type', 'title', 'date', 'time', 'location', 'budget', 'description', 'status'],
  Notifications: ['id', 'userId', 'title', 'message', 'read', 'createdAt'],
  Reports: ['id','type','title','period','status','createdAt','createdBy','reviewNote','secretarySignature','treasurerSignature','chairmanSignature','snapshot','publicSummary','pdfUrl','publishedAt']
};

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = new Date().toISOString().slice(0, 10);

  Object.keys(SHEETS_SCHEMA).forEach(function(name) {
    let sh = ss.getSheetByName(name);
    const expectedHeaders = SHEETS_SCHEMA[name];
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(expectedHeaders);
      sh.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold').setBackground('#087b5a').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    } else {
      const lastCol = Math.max(sh.getLastColumn(), 1);
      const currentHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0];
      expectedHeaders.forEach(function(colName) {
        if (currentHeaders.indexOf(colName) === -1) {
          const newCol = sh.getLastColumn() + 1;
          sh.getRange(1, newCol).setValue(colName).setFontWeight('bold').setBackground('#087b5a').setFontColor('#ffffff');
        }
      });
    }
  });

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  const setSh = ss.getSheetByName('Settings');
  if (setSh.getLastRow() <= 1) {
    const defaultSettings = {
      appName: 'PORTAL RT 01 RW 04',
      rt: 'RT 01 / RW 04 Dusun II',
      rw: 'RW 04',
      dusun: 'Dusun II',
      village: 'Desa Pegandekan, Kec. Kemangkon, Kab. Purbalingga',
      postalCode: '53381',
      chairmanName: 'Imam Abdillah',
      chairmanPhone: '081327456890',
      secretaryName: 'Mutirah',
      treasurerName: 'Narsiti',
      rwHeadName: 'Bpk. Tohirin',
      kadusName: 'Bpk. Sigit Prosetyo',
      bpdName: 'Suwandi',
      perangkatName: 'Hadimin',
      poktanName: 'Imam Suhudi & Rohman',
      securityHead: 'Bapak Supriyanto',
      cloudinaryCloudName: '',
      cloudinaryUploadPreset: '',
      googleClientId: '579943477540-nr8fb4pc761pl82htc2fvq33nb6c4nj0.apps.googleusercontent.com',
      emergencyMessage: 'Harap tetap tenang. Ketua RT 01 (Imam Abdillah) & tim keamanan Dusun II Desa Pegandekan segera menuju lokasi.'
    };
    Object.keys(defaultSettings).forEach(function(k) {
      setSh.appendRow([k, defaultSettings[k]]);
    });
  }

  const offSh = ss.getSheetByName('Officials');
  if (offSh.getLastRow() <= 1) {
    const defaultOfficials = [
      { id: 'off1', order: 1, group: 'Inti RT', roleTitle: 'Ketua RT 01', name: 'Imam Abdillah', phone: '081327456890', period: '2024 - 2029', bio: 'Koordinator utama pemerintahan lingkungan RT 01 RW 04 Dusun II & pelayanan administrasi warga.', photoUrl: '' },
      { id: 'off2', order: 2, group: 'Inti RT', roleTitle: 'Sekretaris RT 01', name: 'Mutirah', phone: '081229988776', period: '2024 - 2029', bio: 'Pengelolaan administrasi surat menyurat, notulensi rapat selapanan, dan arsip data warga.', photoUrl: '' },
      { id: 'off3', order: 3, group: 'Inti RT', roleTitle: 'Bendahara RT 01', name: 'Narsiti', phone: '081228877665', period: '2024 - 2029', bio: 'Pengelolaan keuangan kas RT, pencatatan iuran bulanan, dan pelaporan transparansi anggaran.', photoUrl: '' },
      { id: 'off4', order: 4, group: 'Wilayah & Desa', roleTitle: 'Ketua RW 04', name: 'Bpk. Tohirin', phone: '081327001122', period: '2024 - 2029', bio: 'Koordinator antar RT di lingkungan RW 04 Dusun II Desa Pegandekan.', photoUrl: '' },
      { id: 'off5', order: 5, group: 'Wilayah & Desa', roleTitle: 'Kepala Dusun II', name: 'Bpk. Sigit Prosetyo', phone: '081327003344', period: 'Aktif', bio: 'Pimpinan kewilayahan Dusun II Pemerintah Desa Pegandekan, Kecamatan Kemangkon.', photoUrl: '' },
      { id: 'off6', order: 6, group: 'Wilayah & Desa', roleTitle: 'Perangkat Desa', name: 'Hadimin', phone: '081327005566', period: 'Aktif', bio: 'Pelayanan administrasi pemerintahan desa dan fasilitasi program pembangunan wilayah.', photoUrl: '' },
      { id: 'off7', order: 7, group: 'Lembaga & Poktan', roleTitle: 'Anggota BPD', name: 'Suwandi', phone: '081327007788', period: 'Aktif', bio: 'Badan Permusyawaratan Desa perwakilan aspirasi masyarakat Dusun II Pegandekan.', photoUrl: '' },
      { id: 'off8', order: 8, group: 'Lembaga & Poktan', roleTitle: 'Kelompok Tani', name: 'Imam Suhudi & Rohman', phone: '081327009900', period: 'Aktif', bio: 'Pengurus Kelompok Tani Dusun II (distribusi pupuk, irigasi, dan ketahanan pangan).', photoUrl: '' },
      { id: 'off9', order: 9, group: 'Inti RT', roleTitle: 'Koord. Keamanan & Ronda', name: 'Bapak Supriyanto', phone: '081327112233', period: '2024 - 2029', bio: 'Koordinator jadwal ronda siskamling dan keamanan lingkungan RT 01.', photoUrl: '' }
    ];
    defaultOfficials.forEach(function(o) { appendObj('Officials', o); });
  }

  const userSh = ss.getSheetByName('Users');
  if (userSh.getLastRow() <= 1) {
    appendObj('Users', {
      id: 'u1', nik: 'admin', password: '123', name: 'Imam Abdillah',
      birthPlaceDate: 'Purbalingga, 12 Mei 1978', gender: 'Laki-laki', religion: 'Islam', job: 'Ketua RT 01',
      phone: '081327456890', email: 'ketuart01@pegandekan.desa.id',
      address: 'RT 01 RW 04 Dusun II, Desa Pegandekan, Kec. Kemangkon, Kab. Purbalingga', kkNumber: '3303010101800001',
      houseBlock: 'Blok A No. 01', role: 'ADMIN', status: 'APPROVED', createdAt: today
    });
    appendObj('Users', {
      id: 'u2', nik: '3303010101850001', password: '123', name: 'Budi Santoso',
      birthPlaceDate: 'Purbalingga, 14 Agustus 1985', gender: 'Laki-laki', religion: 'Islam', job: 'Karyawan Swasta',
      phone: '085611112222', email: 'budi@warga.id',
      address: 'RT 01 RW 04 Dusun II, Desa Pegandekan, Kec. Kemangkon, Kab. Purbalingga', kkNumber: '3303010101850001',
      houseBlock: 'Blok A No. 12', role: 'WARGA', status: 'APPROVED', createdAt: today
    });
  }

  const assetSh = ss.getSheetByName('Assets');
  if (assetSh.getLastRow() <= 1) {
    appendObj('Assets', {
      id: 'as1', code: 'INV-RT01-001', name: 'Tenda Terop Hajatan (4x6m)', category: 'Perlengkapan Acara',
      quantity: 2, available: 2, condition: 'Baik', acquisitionYear: '2024', estimatedValue: 6500000,
      location: 'Gudang Inventaris RT 01', description: 'Tenda rangka besi galvanis lengkap terpal biru.',
      rules: 'Gratis untuk warga RT 01 RW 04, maksimal 3 hari.', status: 'ACTIVE'
    });
    appendObj('Assets', {
      id: 'as2', code: 'INV-RT01-002', name: 'Kursi Plastik Napolly', category: 'Furniture',
      quantity: 80, available: 80, condition: 'Baik', acquisitionYear: '2024', estimatedValue: 4800000,
      location: 'Gudang Inventaris RT 01', description: 'Kursi plastik pertemuan dan hajatan warga.',
      rules: 'Wajib dikembalikan bersih dan jumlah utuh.', status: 'ACTIVE'
    });
  }

  getOrCreateDriveFolder();
  return 'Database Portal RT 01 RW 04 Desa Pegandekan berhasil dibuat & disinkronkan!';
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return handleApiRequest(e.parameter.action, e.parameter.args ? JSON.parse(e.parameter.args) : []);
  }
  let tpl;
  try {
    tpl = HtmlService.createHtmlOutputFromFile('Index');
  } catch (err) {
    tpl = HtmlService.createHtmlOutputFromFile('index');
  }
  return tpl
    .setTitle('Sistem Informasi RT 01 RW 04 Dusun II - Desa Pegandekan')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    return handleApiRequest(body.action, body.args || []);
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handleApiRequest(action, args) {
  const allowedActions = {
    getPublicData: getPublicData,
    login: login,
    googleAuth: googleAuth,
    registerCitizen: registerCitizen,
    getSession: getSession,
    getDashboard: getDashboard,
    listOfficials: listOfficials,
    saveOfficial: saveOfficial,
    deleteOfficial: deleteOfficial,
    updateProfile: updateProfile,
    changeOwnPassword: changeOwnPassword,
    listAssets: listAssets,
    saveAsset: saveAsset,
    deleteAsset: deleteAsset,
    listBorrowings: listBorrowings,
    borrowAsset: borrowAsset,
    reviewBorrowing: reviewBorrowing,
    returnBorrowing: returnBorrowing,
    listLetters: listLetters,
    submitLetter: submitLetter,
    updateLetterDriveUrl: updateLetterDriveUrl,
    reviewLetter: reviewLetter,
    getLetterVerification: getLetterVerification,
    listFeedback: listFeedback,
    submitFeedback: submitFeedback,
    replyFeedback: replyFeedback,
    listSOS: listSOS,
    sendSOS: sendSOS,
    handleSOS: handleSOS,
    listDocuments: listDocuments,
    uploadDocument: uploadDocument,
    deleteDocument: deleteDocument,
    listAnnouncements: listAnnouncements,
    saveAnnouncement: saveAnnouncement,
    deleteAnnouncement: deleteAnnouncement,
    listActivities: listActivities,
    saveActivity: saveActivity,
    deleteActivity: deleteActivity,
    listGallery: listGallery,
    saveGallery: saveGallery,
    deleteGallery: deleteGallery,
    listRonda: listRonda,
    saveRonda: saveRonda,
    listPlans: listPlans,
    savePlan: savePlan,
    listUsers: listUsers,
    updateResidentData: updateResidentData,
    createUserByAdmin: createUserByAdmin,
    approveUser: approveUser,
    changeUserStatus: changeUserStatus,
    changeUserRole: changeUserRole,
    listDues: listDues,
    saveDue: saveDue,
    listFinance: listFinance,
    saveFinance: saveFinance,
    createReport: createReport,
    listReports: listReports,
    reviewReport: reviewReport,
    attachReportPdf: attachReportPdf,
    getReportPublicDetail: getReportPublicDetail,
    getReportDraft: getReportDraft,
    exportModule: exportModule,
    getSettings: getSettings,
    saveSettings: saveSettings,
    getNotifications: getNotifications,
    markNotificationRead: markNotificationRead,
    logout: logout
  };
  try {
    if (!action || typeof allowedActions[action] !== 'function') {
      throw new Error('Action API tidak dikenali: ' + action);
    }
    const result = allowedActions[action].apply(null, Array.isArray(args) ? args : []);
    return jsonResponse({ ok: true, data: result });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

// ============================================================================
// HELPER SPREADSHEET & GOOGLE DRIVE
// ============================================================================
function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    setupDatabase();
    sh = ss.getSheetByName(name);
  }
  return sh;
}

function readAll(sheetName) {
  const sh = getSheet(sheetName);
  const values = sh.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0];
  return values.slice(1).map(function(row) {
    const obj = {};
    headers.forEach(function(h, i) {
      let val = row[i];
      if (val instanceof Date) val = val.toISOString();
      obj[h] = val;
    });
    return obj;
  });
}

function appendObj(sheetName, obj) {
  const sh = getSheet(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const row = headers.map(function(h) { return obj[h] !== undefined ? obj[h] : ''; });
  sh.appendRow(row);
  return obj;
}

function updateById(sheetName, id, updates) {
  const sh = getSheet(sheetName);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idIdx = headers.indexOf('id');
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idIdx]) === String(id)) {
      Object.keys(updates).forEach(function(k) {
        const cIdx = headers.indexOf(k);
        if (cIdx !== -1 && updates[k] !== undefined) sh.getRange(r + 1, cIdx + 1).setValue(updates[k]);
      });
      return true;
    }
  }
  return false;
}

function deleteById(sheetName, id) {
  const sh = getSheet(sheetName);
  const values = sh.getDataRange().getValues();
  const idIdx = values[0].indexOf('id');
  for (let r = values.length - 1; r >= 1; r--) {
    if (String(values[r][idIdx]) === String(id)) {
      sh.deleteRow(r + 1);
      return true;
    }
  }
  return false;
}

function getOrCreateDriveFolder() {
  const folders = DriveApp.getFoldersByName(FOLDER_DRIVE_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(FOLDER_DRIVE_NAME);
}

function saveBase64ToDrive(dataUrl, fileName, fallbackMime) {
  if (!dataUrl || dataUrl.indexOf('base64,') === -1) return dataUrl;
  const parts = dataUrl.split('base64,');
  const mimeMatch = parts[0].match(/data:(.*?);/);
  const contentType = (mimeMatch && mimeMatch[1]) ? mimeMatch[1] : (fallbackMime || 'application/octet-stream');
  const bytes = Utilities.base64Decode(parts[1]);
  const blob = Utilities.newBlob(bytes, contentType, fileName);
  const folder = getOrCreateDriveFolder();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  if (contentType.indexOf('image/') === 0) {
    return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
  }
  return file.getUrl();
}

function requireAuth(token) {
  const users = readAll('Users');
  const u = users.find(function(x) { return String(x.id) === String(token); });
  if (!u) throw new Error('Sesi tidak valid. Silakan login ulang.');
  if (u.status === 'SUSPENDED') throw new Error('Akun dinonaktifkan.');
  return u;
}

const PRIVILEGED_ROLES = ['SUPER_ADMIN', 'ADMIN', 'MODERATOR', 'KETUA_RT', 'BENDAHARA_RT', 'SEKRETARIS_RT', 'KEPALA_DUSUN'];
const VALID_USER_ROLES = PRIVILEGED_ROLES.concat(['WARGA']);

function requireRole(token, roles) {
  const u = requireAuth(token);
  const role = String(u.role || 'WARGA').toUpperCase();
  if (roles.indexOf(role) === -1) throw new Error('Akses ditolak. Peran akun Anda tidak memiliki izin untuk tindakan ini.');
  return u;
}

function requireAdmin(token) {
  return requireRole(token, PRIVILEGED_ROLES);
}

function requireSuperAdmin(token) {
  return requireRole(token, ['SUPER_ADMIN']);
}

function userRole(token) {
  const role = String(requireAuth(token).role || 'WARGA').toUpperCase();
  return role === 'PENGURUS' ? 'ADMIN' : role;
}

function requireAnyRole(token, roles) {
  const u = requireAuth(token);
  const role = String(u.role || 'WARGA').toUpperCase() === 'PENGURUS' ? 'ADMIN' : String(u.role || 'WARGA').toUpperCase();
  if (roles.indexOf(role) === -1) throw new Error('Akses ditolak. Jabatan Anda tidak memiliki kewenangan untuk modul ini.');
  return u;
}

const ROLE_ACCESS = {
  SUPER_ADMIN: ['*'],
  ADMIN: ['users.read','users.create','users.approve','users.status','assets.write','borrowings.review','letters.review','feedback.reply','sos.handle','documents.delete','content.write','ronda.write','plans.write','dues.read','dues.write','finance.read','finance.write','reports.export','settings.write','officials.write'],
  MODERATOR: ['content.write','feedback.reply'],
  KETUA_RT: ['users.read','users.approve','users.status','borrowings.review','letters.review','feedback.reply','sos.handle','assets.write','dues.read','finance.read','reports.export','ronda.write','plans.write','officials.write'],
  BENDAHARA_RT: ['dues.read','dues.write','finance.read','finance.write','reports.export'],
  SEKRETARIS_RT: ['letters.review','documents.delete','content.write','ronda.write','plans.write','reports.export','officials.write'],
  KEPALA_DUSUN: ['reports.export']
};

function requirePermission(token, permission) {
  const u = requireAuth(token);
  let role = String(u.role || 'WARGA').toUpperCase();
  if (role === 'PENGURUS') role = 'ADMIN';
  const allowed = ROLE_ACCESS[role] || [];
  if (allowed.indexOf('*') === -1 && allowed.indexOf(permission) === -1) {
    throw new Error('Akses ditolak. Jabatan ' + role + ' tidak memiliki izin untuk tindakan ini.');
  }
  return u;
}

/**
 * Jalankan satu kali dari editor Apps Script:
 * setSuperAdminUtama('NIK_AKUN')
 * NIK tidak disimpan di source code; hanya role akun yang diperbarui di Sheet Users.
 */
function setSuperAdminUtama(nik) {
  const targetNik = String(nik || '').trim();
  if (!/^\d{16}$/.test(targetNik)) throw new Error('Masukkan NIK 16 digit yang benar.');
  const sh = getSheet('Users');
  const users = readAll('Users');
  const matches = users.filter(function(u) { return String(u.nik).trim() === targetNik; });
  if (matches.length !== 1) throw new Error('Akun tidak ditemukan atau NIK tidak unik.');
  const target = matches[0];
  if (String(target.status).toUpperCase() !== 'APPROVED') throw new Error('Akun harus berstatus APPROVED sebelum diangkat menjadi Super Admin.');
  users.forEach(function(u) {
    if (String(u.role).toUpperCase() === 'SUPER_ADMIN' && String(u.id) !== String(target.id)) {
      updateById('Users', u.id, { role: 'ADMIN' });
    }
  });
  updateById('Users', target.id, { role: 'SUPER_ADMIN' });
  return 'Super Admin utama berhasil ditetapkan untuk akun ' + String(target.name || target.nik) + '.';
}

// ============================================================================
// ENDPOINT API PORTAL RT 01 RW 04
// ============================================================================
function getSettingsMap() {
  const rows = readAll('Settings');
  const map = {};
  rows.forEach(function(r) { map[r.key] = r.value; });
  return map;
}

function getPublicData() {
  const settings = getSettingsMap();
  const officials = readAll('Officials').sort(function(a, b) { return Number(a.order || 99) - Number(b.order || 99); });
  const announcements = readAll('Announcements').filter(function(a) { return a.status === 'PUBLISHED'; }).reverse();
  const activities = readAll('Activities').reverse();
  const gallery = readAll('Gallery').reverse();
  const ronda = readAll('Ronda').reverse();
  const assets = readAll('Assets').filter(function(a) { return a.status === 'ACTIVE'; });
  const plans = readAll('Plans').reverse();
  const users = readAll('Users');
  const finance = readAll('Finance');

  const income = finance.filter(function(r) { return String(r.type).toUpperCase() === 'INCOME'; }).reduce(function(a, b) { return a + Number(b.amount || 0); }, 0);
  const expense = finance.filter(function(r) { return String(r.type).toUpperCase() === 'EXPENSE'; }).reduce(function(a, b) { return a + Number(b.amount || 0); }, 0);

  return {
    settings: settings,
    officials: officials,
    announcements: announcements,
    activities: activities,
    gallery: gallery,
    ronda: ronda,
    assets: assets,
    plans: plans,
    reports: readAll('Reports').filter(function(r) { return String(r.status) === 'PUBLISHED'; }).map(function(r) { return publicReportShape(r); }).reverse(),
    stats: {
      residents: users.filter(function(u) { return u.status === 'APPROVED'; }).length,
      activities: activities.length,
      assets: assets.reduce(function(a, b) { return a + Number(b.available || 0); }, 0),
      kasBalance: income - expense
    }
  };
}

function listOfficials(token) {
  requireAuth(token);
  return readAll('Officials').sort(function(a, b) { return Number(a.order || 99) - Number(b.order || 99); });
}

function saveOfficial(token, data) {
  requirePermission(token, 'officials.write');
  if (!data || typeof data !== 'object') throw new Error('Data pengurus tidak valid.');
  let photoUrl = String(data.photoUrl || '').trim();
  if (photoUrl.indexOf('base64,') !== -1) {
    if (!/^data:image\/webp;base64,[A-Za-z0-9+/=]+$/.test(photoUrl)) {
      throw new Error('Foto harus berupa gambar WebP hasil kompresi.');
    }
    if (photoUrl.length > 4 * 1024 * 1024) {
      throw new Error('Ukuran foto terlalu besar. Silakan unggah foto yang lebih kecil.');
    }
    photoUrl = saveBase64ToDrive(photoUrl, 'Pengurus_' + String(data.name || 'RT01').replace(/[^a-zA-Z0-9_-]+/g, '_') + '.webp', 'image/webp');
  } else if (photoUrl && !/^https:\/\//i.test(photoUrl)) {
    throw new Error('Tautan foto harus menggunakan HTTPS.');
  }
  const payload = Object.assign({}, data, { photoUrl: photoUrl });
  if (data.id) {
    updateById('Officials', data.id, payload);
    return payload;
  }
  return appendObj('Officials', Object.assign({ id: 'off' + Date.now() }, payload));
}

function deleteOfficial(token, id) {
  requirePermission(token, 'officials.write');
  return deleteById('Officials', id);
}

function login(payload) {
  const users = readAll('Users');
  const u = users.find(function(x) {
    return (String(x.nik) === String(payload.nik) || String(x.email) === String(payload.nik)) && String(x.password) === String(payload.password);
  });
  if (!u) throw new Error('NIK/Username atau Password salah.');
  if (u.status === 'PENDING') throw new Error('Akun Anda masih menunggu persetujuan Ketua RT 01.');
  if (u.status === 'SUSPENDED') throw new Error('Akun Anda dinonaktifkan. Hubungi pengurus RT.');
  const safeUser = Object.assign({}, u);
  delete safeUser.password;
  return { token: u.id, user: safeUser };
}

function getConfiguredGoogleClientId() {
  const settings = getSettingsMap();
  const clientId = String(settings.googleClientId || '').trim();
  if (!clientId) throw new Error('Google Client ID belum dikonfigurasi pada Pengaturan.');
  return clientId;
}

function verifyGoogleIdToken(idToken) {
  if (!idToken || typeof idToken !== 'string' || idToken.length > 10000) {
    throw new Error('Token Google tidak valid. Silakan masuk ulang.');
  }
  const url = 'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken);
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) {
    throw new Error('Verifikasi Google gagal. Silakan coba masuk kembali.');
  }
  let claims;
  try {
    claims = JSON.parse(response.getContentText());
  } catch (err) {
    throw new Error('Respons verifikasi Google tidak dapat dibaca.');
  }
  const expectedClientId = getConfiguredGoogleClientId();
  const issuer = String(claims.iss || '');
  const email = String(claims.email || '').trim().toLowerCase();
  const verified = claims.email_verified === true || String(claims.email_verified).toLowerCase() === 'true';
  if (String(claims.aud || '') !== expectedClientId ||
      (issuer !== 'accounts.google.com' && issuer !== 'https://accounts.google.com') ||
      Number(claims.exp || 0) <= Math.floor(Date.now() / 1000) ||
      !verified || !email || !claims.sub) {
    throw new Error('Identitas Google tidak valid atau email belum terverifikasi.');
  }
  return {
    email: email,
    name: String(claims.name || claims.given_name || '').trim(),
    subject: String(claims.sub)
  };
}

function googleAuth(payload) {
  const identity = verifyGoogleIdToken(payload && payload.credential);
  const users = readAll('Users');
  const u = users.find(function(x) { return String(x.email || '').trim().toLowerCase() === identity.email; });

  if (!u) {
    return {
      isNewUser: true,
      profile: { email: identity.email, name: identity.name }
    };
  }
  if (u.status === 'PENDING') {
    throw new Error('Data warga untuk email Google ini sudah terkirim dan sedang menunggu ACC Ketua RT 01.');
  }
  if (u.status === 'SUSPENDED' || u.status === 'REJECTED') {
    throw new Error('Akun Anda tidak aktif. Hubungi pengurus RT 01.');
  }
  const safeUser = Object.assign({}, u);
  delete safeUser.password;
  return { isNewUser: false, token: u.id, user: safeUser };
}

function registerCitizen(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('Data pendaftaran tidak valid.');
  const users = readAll('Users');
  const nik = String(payload.nik || '').trim();
  if (!/^\d{16}$/.test(nik)) throw new Error('NIK harus terdiri dari 16 digit angka.');
  let email = String(payload.email || '').trim().toLowerCase();
  if (payload.googleCredential) {
    const identity = verifyGoogleIdToken(payload.googleCredential);
    if (email && email !== identity.email) {
      throw new Error('Email pendaftaran tidak sama dengan akun Google yang diverifikasi.');
    }
    email = identity.email;
  }
  if (users.some(function(u) { return String(u.nik) === nik; })) {
    throw new Error('NIK sudah terdaftar di sistem.');
  }
  if (email && users.some(function(u) { return String(u.email || '').trim().toLowerCase() === email; })) {
    throw new Error('Email ini sudah terdaftar. Silakan langsung login.');
  }
  if (!String(payload.name || '').trim() || !String(payload.phone || '').trim() ||
      !String(payload.address || '').trim() || !String(payload.password || '')) {
    throw new Error('Nama, nomor HP, alamat, dan password wajib diisi.');
  }
  const now = new Date().toISOString();
  appendObj('Users', {
    id: 'u' + Date.now(),
    nik: nik,
    password: String(payload.password),
    name: String(payload.name).trim(),
    birthPlaceDate: payload.birthPlaceDate || '',
    gender: payload.gender || 'Laki-laki',
    religion: payload.religion || 'Islam',
    job: payload.job || '',
    phone: String(payload.phone).trim(),
    email: email,
    address: String(payload.address).trim(),
    kkNumber: payload.kkNumber || '',
    houseBlock: payload.houseBlock || '',
    role: 'WARGA',
    status: 'PENDING',
    createdAt: now
  });
  return { message: 'Pendaftaran berhasil! Mohon tunggu persetujuan (ACC) Ketua RT 01.' };
}

function getSession(token) {
  const users = readAll('Users');
  const u = users.find(function(x) { return String(x.id) === String(token); });
  if (!u) return { ok: false };
  const safeUser = Object.assign({}, u);
  delete safeUser.password;
  return { ok: true, user: safeUser };
}

function getDashboard(token) {
  const u = requireAuth(token);
  const role = String(u.role || '').toUpperCase() === 'PENGURUS' ? 'ADMIN' : String(u.role || '').toUpperCase();
  const canManageResidents = ['SUPER_ADMIN','ADMIN','KETUA_RT'].indexOf(role) !== -1;
  const canReviewLetters = ['SUPER_ADMIN','ADMIN','KETUA_RT','SEKRETARIS_RT','BENDAHARA_RT'].indexOf(role) !== -1;
  const canReviewBorrowings = ['SUPER_ADMIN','ADMIN','KETUA_RT'].indexOf(role) !== -1;
  const canHandleSOS = ['SUPER_ADMIN','ADMIN','KETUA_RT'].indexOf(role) !== -1;
  const admin = role !== 'WARGA';
  const users = readAll('Users');
  const borrowings = readAll('Borrowings').reverse();
  const letters = readAll('Letters').reverse();
  const feedback = readAll('Feedback').reverse();
  const dues = readAll('Dues');
  const finance = readAll('Finance');
  const sos = readAll('SOS').reverse();
  const notifications = readAll('Notifications').reverse();

  const income = finance.filter(function(r) { return String(r.type).toUpperCase() === 'INCOME'; }).reduce(function(a, b) { return a + Number(b.amount || 0); }, 0);
  const expense = finance.filter(function(r) { return String(r.type).toUpperCase() === 'EXPENSE'; }).reduce(function(a, b) { return a + Number(b.amount || 0); }, 0);

  return {
    user: u,
    settings: getSettingsMap(),
    stats: {
      residents: users.filter(function(x) { return x.status === 'APPROVED'; }).length,
      pendingUsers: users.filter(function(x) { return x.status === 'PENDING'; }).length,
      pendingBorrowings: borrowings.filter(function(x) { return x.status === 'PENDING'; }).length,
      pendingLetters: letters.filter(function(x) { return ['PENDING','PENDING_SECRETARY','PENDING_TREASURER','PENDING_CHAIRMAN'].indexOf(String(x.status)) !== -1; }).length,
      openFeedback: feedback.filter(function(x) { return x.status === 'OPEN'; }).length,
      duesPaid: dues.filter(function(x) { return x.status === 'PAID'; }).reduce(function(a, b) { return a + Number(b.amount || 0); }, 0),
      kasBalance: income - expense,
      openSOS: sos.filter(function(x) { return x.status === 'OPEN'; }).length
    },
    announcements: readAll('Announcements').reverse(),
    activities: readAll('Activities').reverse(),
    pendingUsers: canManageResidents ? users.filter(function(x) { return x.status === 'PENDING'; }) : [],
    pendingLetters: canReviewLetters ? letters.filter(function(x) { return ['PENDING','PENDING_SECRETARY','PENDING_TREASURER','PENDING_CHAIRMAN'].indexOf(String(x.status)) !== -1; }) : [],
    pendingBorrowings: canReviewBorrowings ? borrowings.filter(function(x) { return x.status === 'PENDING'; }) : [],
    sos: canHandleSOS ? sos.filter(function(x) { return x.status === 'OPEN'; }) : sos.filter(function(x) { return x.status === 'OPEN' && x.userId === u.id; }),
    notifications: notifications.filter(function(n) { return n.userId === 'ALL' || String(n.userId) === String(u.id); })
  };
}

function updateProfile(token, data) {
  const u = requireAuth(token);
  updateById('Users', u.id, {
    name: data.name,
    phone: data.phone,
    email: data.email,
    address: data.address
  });
  return { user: Object.assign({}, u, data) };
}

function changeOwnPassword(token, oldPass, newPass) {
  const u = requireAuth(token);
  if (String(u.password) !== String(oldPass)) throw new Error('Password lama tidak sesuai.');
  updateById('Users', u.id, { password: newPass });
  return true;
}

function listAssets(token) {
  if (token) requireAuth(token);
  return readAll('Assets').reverse();
}

function saveAsset(token, data) {
  requirePermission(token, 'assets.write');
  const existing = readAll('Assets');
  const autoCode = data.code || ('INV-RT01-' + String(existing.length + 1).padStart(3, '0'));
  if (data.id) {
    updateById('Assets', data.id, data);
    return data;
  }
  return appendObj('Assets', Object.assign({
    id: 'as' + Date.now(),
    code: autoCode,
    available: data.quantity,
    status: 'ACTIVE'
  }, data));
}

function deleteAsset(token, id) {
  requirePermission(token, 'assets.write');
  return deleteById('Assets', id);
}

function listBorrowings(token) {
  const u = requireAuth(token);
  const rows = readAll('Borrowings').reverse();
  return ['SUPER_ADMIN','ADMIN','KETUA_RT'].indexOf(String(u.role || '').toUpperCase()) !== -1 || String(u.role).toUpperCase() === 'PENGURUS' ? rows : rows.filter(function(b) { return b.userId === u.id; });
}

function borrowAsset(token, data) {
  let u = null;
  if (token && token !== 'PUBLIC_GUEST') {
    u = requireAuth(token);
  }
  const assets = readAll('Assets');
  const asset = assets.find(function(a) { return a.id === data.assetId; });
  if (!asset || Number(asset.available) < Number(data.quantity)) {
    throw new Error('Stok aset tidak mencukupi.');
  }

  const allBorrowings = readAll('Borrowings');
  const autoNo = String(allBorrowings.length + 1).padStart(3, '0') + '/BA-INV/RT01-RW04/PGD/' + new Date().getFullYear();
  const isAdminDirect = u && ['SUPER_ADMIN','ADMIN','KETUA_RT','PENGURUS'].indexOf(String(u.role || '').toUpperCase()) !== -1 && data.directApprove;

  if (isAdminDirect) {
    updateById('Assets', asset.id, { available: Math.max(0, Number(asset.available) - Number(data.quantity)) });
  }

  return appendObj('Borrowings', {
    id: 'b' + Date.now(),
    letterNumber: autoNo,
    userId: u ? u.id : 'PUBLIC',
    userName: data.borrowerName || (u ? u.name : 'Warga'),
    nik: data.nik || (u ? u.nik : '-'),
    phone: data.phone || (u ? u.phone : '-'),
    address: data.address || (u ? u.address : 'RT 01 RW 04 Dusun II, Desa Pegandekan'),
    assetId: asset.id,
    assetName: asset.name,
    startDate: data.startDate,
    endDate: data.endDate,
    quantity: Number(data.quantity),
    purpose: data.purpose,
    status: isAdminDirect ? 'APPROVED' : 'PENDING',
    reviewNote: isAdminDirect ? 'Disetujui Ketua RT & Bendahara' : '',
    createdAt: new Date().toISOString()
  });
}

function reviewBorrowing(token, id, status, note) {
  requirePermission(token, 'borrowings.review');
  const b = readAll('Borrowings').find(function(x) { return x.id === id; });
  if (b) {
    updateById('Borrowings', id, { status: status, reviewNote: note });
    if (status === 'APPROVED') {
      const asset = readAll('Assets').find(function(a) { return a.id === b.assetId; });
      if (asset) updateById('Assets', asset.id, { available: Math.max(0, Number(asset.available) - Number(b.quantity)) });
    }
  }
  return true;
}

function returnBorrowing(token, id) {
  requirePermission(token, 'borrowings.review');
  const b = readAll('Borrowings').find(function(x) { return x.id === id; });
  if (b && b.status === 'APPROVED') {
    updateById('Borrowings', id, { status: 'RETURNED' });
    const asset = readAll('Assets').find(function(a) { return a.id === b.assetId; });
    if (asset) updateById('Assets', asset.id, { available: Math.min(Number(asset.quantity), Number(asset.available) + Number(b.quantity)) });
  }
  return true;
}

function listLetters(token) {
  ensureLetterApprovalColumns();
  const u = requireAuth(token);
  const rows = readAll('Letters').reverse();
  return ['SUPER_ADMIN','ADMIN','KETUA_RT','SEKRETARIS_RT','BENDAHARA_RT'].indexOf(String(u.role || '').toUpperCase()) !== -1 || String(u.role).toUpperCase() === 'PENGURUS' ? rows : rows.filter(function(l) { return l.userId === u.id; });
}

function ensureLetterApprovalColumns() {
  const sh = getSheet('Letters');
  const headers = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  ['requiresTreasurer', 'secretarySignature', 'treasurerSignature', 'chairmanSignature'].forEach(function(name) {
    if (headers.indexOf(name) === -1) {
      const col = sh.getLastColumn() + 1;
      sh.getRange(1, col).setValue(name).setFontWeight('bold').setBackground('#087b5a').setFontColor('#ffffff');
    }
  });
}

function letterNeedsTreasurer(data) {
  const text = String((data && data.type) || '') + ' ' + String((data && data.purpose) || '');
  return /keuangan|kas|iuran|pembayaran|dana|anggaran|bantuan|penerimaan|pengeluaran|bendahara|transaksi|biaya|modal|pinjaman|rekening|pencairan|sumbangan|donasi|hibah|pajak|tagihan|utang|piutang/i.test(text);
}

function submitLetter(token, data) {
  ensureLetterApprovalColumns();
  const u = requireAuth(token);
  const existing = readAll('Letters');
  const romawi = ['I','II','III','IV','V','VI','VII','VIII','IX','X','XI','XII'][new Date().getMonth()];
  const autoNo = data.letterNumber || (String(existing.length + 1).padStart(3, '0') + '/RT01-RW04/PGD/' + romawi + '/' + new Date().getFullYear());
  const requiresTreasurer = letterNeedsTreasurer(data);
  return appendObj('Letters', {
    id: 'l' + Date.now() + Utilities.getUuid().replace(/-/g, '').slice(0, 8),
    userId: u.id,
    userName: data.applicantName || u.name,
    nik: data.nik || u.nik,
    kkNumber: data.kkNumber || u.kkNumber || '-',
    birthPlaceDate: data.birthPlaceDate || u.birthPlaceDate || '-',
    gender: data.gender || u.gender || 'Laki-laki',
    religion: data.religion || u.religion || 'Islam',
    job: data.job || u.job || '-',
    address: data.address || u.address || 'RT 01 RW 04 Dusun II, Desa Pegandekan',
    type: data.type,
    purpose: data.purpose,
    status: 'PENDING_SECRETARY',
    letterNumber: autoNo,
    note: 'Menunggu verifikasi Sekretaris RT',
    driveUrl: '',
    createdAt: new Date().toISOString(),
    requiresTreasurer: requiresTreasurer ? 'TRUE' : 'FALSE',
    secretarySignature: '',
    treasurerSignature: '',
    chairmanSignature: ''
  });
}

function updateLetterDriveUrl(token, id, driveUrl) {
  const u = requireAuth(token);
  const target = readAll('Letters').find(function(x) { return String(x.id) === String(id); });
  const role = String(u.role || '').toUpperCase();
  const canManage = ['SUPER_ADMIN','ADMIN','KETUA_RT','SEKRETARIS_RT','PENGURUS'].indexOf(role) !== -1;
  if (!target || (target.userId !== u.id && !canManage)) throw new Error('Anda tidak berhak mengubah tautan dokumen surat ini.');
  return updateById('Letters', id, { driveUrl: driveUrl || '' });
}

function reviewLetter(token, id, decision, letterNumber, note) {
  ensureLetterApprovalColumns();
  const u = requireAuth(token);
  const role = String(u.role || 'WARGA').toUpperCase();
  const rows = readAll('Letters');
  const letter = rows.find(function(x) { return String(x.id) === String(id); });
  if (!letter) throw new Error('Surat tidak ditemukan.');
  if (['APPROVED','REJECTED'].indexOf(String(letter.status)) !== -1) throw new Error('Surat sudah selesai diproses dan tidak dapat diubah.');
  const status = String(letter.status || 'PENDING_SECRETARY');
  const requiresTreasurer = String(letter.requiresTreasurer).toUpperCase() === 'TRUE' || (letter.requiresTreasurer === '' && letterNeedsTreasurer(letter));
  const action = String(decision || '').toUpperCase();
  let nextStatus = status;
  let nextNote = note || '';
  const stamp = JSON.stringify({ userId: u.id, name: u.name || 'Pengurus', role: role, signedAt: new Date().toISOString() });

  if (action === 'REJECTED') {
    const canReject = (role === 'SEKRETARIS_RT' && ['PENDING','PENDING_SECRETARY'].indexOf(status) !== -1) ||
      (role === 'BENDAHARA_RT' && requiresTreasurer && status === 'PENDING_TREASURER') ||
      (role === 'KETUA_RT' && status === 'PENDING_CHAIRMAN');
    if (!canReject) throw new Error('Anda tidak memiliki kewenangan menolak surat pada tahap ini.');
    nextStatus = 'REJECTED';
    nextNote = note || 'Pengajuan surat ditolak oleh ' + role;
  } else if (action === 'SIGN' || action === 'APPROVED') {
    if (role === 'SEKRETARIS_RT' && ['PENDING','PENDING_SECRETARY'].indexOf(status) !== -1) {
      updateById('Letters', id, { secretarySignature: stamp });
      nextStatus = requiresTreasurer ? 'PENDING_TREASURER' : 'PENDING_CHAIRMAN';
      nextNote = requiresTreasurer ? 'Terverifikasi Sekretaris; menunggu tanda tangan Bendahara RT' : 'Terverifikasi Sekretaris; menunggu persetujuan Ketua RT';
    } else if (role === 'BENDAHARA_RT' && requiresTreasurer && status === 'PENDING_TREASURER') {
      updateById('Letters', id, { treasurerSignature: stamp });
      nextStatus = 'PENDING_CHAIRMAN';
      nextNote = 'Terverifikasi Bendahara; menunggu persetujuan Ketua RT';
    } else if (role === 'KETUA_RT' && status === 'PENDING_CHAIRMAN') {
      updateById('Letters', id, { chairmanSignature: stamp });
      nextStatus = 'APPROVED';
      nextNote = note || 'Disetujui dan ditandatangani Ketua RT 01 RW 04';
    } else {
      throw new Error('Tahap persetujuan belum menjadi kewenangan jabatan Anda.');
    }
  } else {
    throw new Error('Keputusan persetujuan tidak dikenal.');
  }

  updateById('Letters', id, {
    status: nextStatus,
    letterNumber: letterNumber || letter.letterNumber || '-',
    note: nextNote
  });
  return { ok: true, status: nextStatus, note: nextNote };
}

function parseLetterSignature(value) {
  if (!value) return null;
  try {
    const data = typeof value === 'string' ? JSON.parse(value) : value;
    if (!data || !data.name || !data.role || !data.signedAt) return null;
    return { name: String(data.name), role: String(data.role), signedAt: String(data.signedAt) };
  } catch (err) {
    return null;
  }
}

function getLetterVerification(id) {
  ensureLetterApprovalColumns();
  const letter = readAll('Letters').find(function(x) { return String(x.id) === String(id); });
  if (!letter) return { valid: false, message: 'Nomor verifikasi tidak ditemukan.' };
  const status = String(letter.status || 'PENDING');
  const approved = status === 'APPROVED';
  return {
    valid: approved,
    letterNumber: String(letter.letterNumber || '-'),
    letterType: String(letter.type || 'Surat RT'),
    status: status,
    statusLabel: approved ? 'SAH — DISETUJUI' : (status === 'REJECTED' ? 'DITOLAK' : 'BELUM SELESAI / MENUNGGU PERSETUJUAN'),
    createdAt: String(letter.createdAt || ''),
    signatures: {
      secretary: parseLetterSignature(letter.secretarySignature),
      treasurer: parseLetterSignature(letter.treasurerSignature),
      chairman: parseLetterSignature(letter.chairmanSignature)
    },
    village: 'RT 01 RW 04 Dusun II, Desa Pegandekan, Kecamatan Kemangkon, Kabupaten Purbalingga'
  };
}

function listFeedback(token) {
  const u = requireAuth(token);
  const rows = readAll('Feedback').reverse();
  return ['SUPER_ADMIN','ADMIN','MODERATOR','KETUA_RT'].indexOf(String(u.role || '').toUpperCase()) !== -1 || String(u.role).toUpperCase() === 'PENGURUS' ? rows : rows.filter(function(f) { return f.userId === u.id; });
}

function submitFeedback(token, data) {
  const u = requireAuth(token);
  const existing = readAll('Feedback');
  const autoNo = String(existing.length + 1).padStart(3, '0') + '/ASP-RT01/RW04/PGD/' + new Date().getFullYear();
  return appendObj('Feedback', {
    id: 'fb' + Date.now(),
    letterNumber: autoNo,
    userId: u.id,
    userName: u.name,
    nik: u.nik,
    address: u.address || 'RT 01 RW 04 Dusun II, Desa Pegandekan',
    category: data.category,
    title: data.title,
    message: data.message,
    status: 'OPEN',
    reply: '',
    createdAt: new Date().toISOString()
  });
}

function replyFeedback(token, id, reply) {
  requirePermission(token, 'feedback.reply');
  return updateById('Feedback', id, { reply: reply, status: 'ANSWERED' });
}

function listSOS(token) {
  const u = requireAuth(token);
  const rows = readAll('SOS').reverse();
  const role = String(u.role || '').toUpperCase();
  return ['SUPER_ADMIN','ADMIN','KETUA_RT'].indexOf(role) !== -1 || role === 'PENGURUS' ? rows : rows.filter(function(x) { return x.userId === u.id; });
}

function sendSOS(token, data) {
  const u = requireAuth(token);
  return appendObj('SOS', {
    id: 'sos' + Date.now(), userId: u.id, name: u.name, phone: u.phone,
    location: data.location, message: data.message, status: 'OPEN', note: '', createdAt: new Date().toISOString()
  });
}

function handleSOS(token, id, status, note) {
  requirePermission(token, 'sos.handle');
  return updateById('SOS', id, { status: status || 'HANDLED', note: note || 'Sudah ditangani' });
}

function listDocuments(token) {
  const u = requireAuth(token);
  const rows = readAll('Documents').reverse();
  return ['SUPER_ADMIN','ADMIN','KETUA_RT','SEKRETARIS_RT'].indexOf(String(u.role || '').toUpperCase()) !== -1 || String(u.role).toUpperCase() === 'PENGURUS' ? rows : rows.filter(function(d) { return d.userId === u.id; });
}

function uploadDocument(token, data) {
  const u = requireAuth(token);
  let fileUrl = '#';
  if (data.data && data.data.indexOf('base64,') !== -1) {
    const parts = data.data.split('base64,');
    const contentType = data.mimeType || 'application/octet-stream';
    const bytes = Utilities.base64Decode(parts[1]);
    if (contentType === 'application/pdf') {
      const header = Utilities.newBlob(bytes).getDataAsString().slice(0, 5);
      if (header !== '%PDF-') throw new Error('File yang dikirim bukan PDF yang valid. Dokumen tidak disimpan ke Google Drive.');
    }
    const blob = Utilities.newBlob(bytes, contentType, u.name + '_' + data.type + '_' + data.name);
    const folder = getOrCreateDriveFolder();
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = file.getUrl();
  }
  return appendObj('Documents', {
    id: 'doc' + Date.now(), userId: u.id, userName: u.name,
    name: data.name, type: data.type, mimeType: data.mimeType || '',
    note: data.note || '', status: 'APPROVED',
    url: fileUrl, createdAt: new Date().toISOString()
  });
}

function deleteDocument(token, id) {
  requirePermission(token, 'documents.delete');
  return deleteById('Documents', id);
}

function listAnnouncements(token) {
  requireAuth(token);
  return readAll('Announcements').reverse();
}

function saveAnnouncement(token, data) {
  requirePermission(token, 'content.write');
  return appendObj('Announcements', Object.assign({ id: 'an' + Date.now(), publishAt: new Date().toISOString() }, data));
}

function deleteAnnouncement(token, id) {
  requirePermission(token, 'content.write');
  return deleteById('Announcements', id);
}

function listActivities(token) {
  requireAuth(token);
  return readAll('Activities').reverse();
}

function saveActivity(token, data) {
  requirePermission(token, 'content.write');
  return appendObj('Activities', Object.assign({ id: 'ac' + Date.now(), status: 'PLANNED' }, data));
}

function deleteActivity(token, id) {
  requirePermission(token, 'content.write');
  return deleteById('Activities', id);
}

function listGallery(token) {
  requireAuth(token);
  return readAll('Gallery').reverse();
}

function saveGallery(token, data) {
  requirePermission(token, 'content.write');
  let mediaUrl = data.imageUrl;
  if (mediaUrl && mediaUrl.indexOf('base64,') !== -1) {
    const parts = mediaUrl.split('base64,');
    const isVideo = data.mediaType === 'video';
    const mime = isVideo ? 'video/mp4' : 'image/webp';
    const ext = isVideo ? '.mp4' : '.webp';
    const bytes = Utilities.base64Decode(parts[1]);
    const blob = Utilities.newBlob(bytes, mime, 'Galeri_RT01_' + Date.now() + ext);
    const folder = getOrCreateDriveFolder();
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    mediaUrl = isVideo
      ? 'https://drive.google.com/file/d/' + file.getId() + '/preview'
      : 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
  }
  return appendObj('Gallery', {
    id: 'gal' + Date.now(),
    title: data.title,
    category: data.category,
    mediaType: data.mediaType || 'image',
    storage: data.storage || 'Drive WebP',
    date: data.date,
    imageUrl: mediaUrl,
    description: data.description || ''
  });
}

function deleteGallery(token, id) {
  requirePermission(token, 'content.write');
  return deleteById('Gallery', id);
}

function listRonda(token) {
  requireAuth(token);
  return readAll('Ronda').reverse();
}

function saveRonda(token, data) {
  requirePermission(token, 'ronda.write');
  return appendObj('Ronda', Object.assign({ id: 'r' + Date.now(), status: 'PLANNED' }, data));
}

function listPlans(token) {
  requireAuth(token);
  return readAll('Plans').reverse();
}

function savePlan(token, data) {
  requirePermission(token, 'plans.write');
  return appendObj('Plans', Object.assign({ id: 'pl' + Date.now(), status: 'PLANNED' }, data));
}

function listUsers(token, filter) {
  requirePermission(token, 'users.read');
  const rows = readAll('Users').map(function(u) {
    const c = Object.assign({}, u);
    delete c.password;
    return c;
  });
  return (filter && filter.status) ? rows.filter(function(u) { return u.status === filter.status; }) : rows;
}

function updateResidentData(token, id, data) {
  const actor = requireAnyRole(token, ['SUPER_ADMIN','ADMIN','KETUA_RT']);
  const target = readAll('Users').find(function(u) { return String(u.id) === String(id); });
  if (!target) throw new Error('Data warga tidak ditemukan.');
  if (String(actor.role).toUpperCase() === 'KETUA_RT' && String(target.role).toUpperCase() !== 'WARGA') {
    throw new Error('Ketua RT hanya dapat mengedit data akun warga, bukan akun pengurus atau administrator.');
  }
  const input = data || {};
  const allowedFields = ['nik','name','birthPlaceDate','gender','religion','job','phone','email','address','kkNumber','houseBlock'];
  const updates = {};
  allowedFields.forEach(function(key) {
    if (Object.prototype.hasOwnProperty.call(input, key)) {
      updates[key] = String(input[key] == null ? '' : input[key]).trim();
    }
  });
  if (updates.name !== undefined && !updates.name) throw new Error('Nama warga wajib diisi.');
  if (updates.nik !== undefined) {
    if (!/^\d{16}$/.test(updates.nik)) throw new Error('NIK harus terdiri dari 16 digit angka.');
    const duplicate = readAll('Users').some(function(u) {
      return String(u.id) !== String(id) && String(u.nik) === updates.nik;
    });
    if (duplicate) throw new Error('NIK sudah digunakan oleh akun lain.');
  }
  if (!Object.keys(updates).length) throw new Error('Tidak ada data yang diperbarui.');
  return updateById('Users', id, updates);
}

function createUserByAdmin(token, data) {
  const actor = requireAnyRole(token, ['SUPER_ADMIN','ADMIN']);
  if (readAll('Users').some(function(u) { return String(u.nik) === String(data.nik); })) {
    throw new Error('NIK sudah terdaftar.');
  }
  const requestedRole = String(data.role || 'WARGA').toUpperCase();
  if (requestedRole !== 'WARGA' && String(actor.role).toUpperCase() !== 'SUPER_ADMIN') {
    throw new Error('Hanya Super Admin yang dapat membuat akun dengan peran pengurus.');
  }
  if (VALID_USER_ROLES.indexOf(requestedRole) === -1) throw new Error('Peran pengguna tidak valid.');
  if (requestedRole === 'SUPER_ADMIN') throw new Error('Super Admin utama hanya dapat ditetapkan melalui prosedur aktivasi khusus.');
  const payload = Object.assign({}, data, { role: requestedRole, id: 'u' + Date.now(), status: 'APPROVED', createdAt: new Date().toISOString() });
  return appendObj('Users', payload);
}

function approveUser(token, id, action) {
  requirePermission(token, 'users.approve');
  if (['APPROVE','REJECT'].indexOf(String(action || '').toUpperCase()) === -1) throw new Error('Aksi persetujuan tidak valid.');
  const target = readAll('Users').find(function(u) { return String(u.id) === String(id); });
  if (target && String(target.role).toUpperCase() === 'SUPER_ADMIN') throw new Error('Status Super Admin utama tidak dapat diubah melalui persetujuan warga.');
  return updateById('Users', id, { status: String(action).toUpperCase() === 'APPROVE' ? 'APPROVED' : 'REJECTED' });
}

function changeUserStatus(token, id, status) {
  requirePermission(token, 'users.status');
  if (['APPROVED','SUSPENDED'].indexOf(String(status || '').toUpperCase()) === -1) throw new Error('Status akun tidak valid.');
  const target = readAll('Users').find(function(u) { return String(u.id) === String(id); });
  if (target && String(target.role).toUpperCase() === 'SUPER_ADMIN') throw new Error('Akun Super Admin utama tidak dapat dinonaktifkan.');
  return updateById('Users', id, { status: status });
}

function changeUserRole(token, id, role) {
  requireSuperAdmin(token);
  const nextRole = String(role || '').toUpperCase();
  if (VALID_USER_ROLES.indexOf(nextRole) === -1) throw new Error('Peran pengguna tidak valid.');
  const target = readAll('Users').find(function(u) { return String(u.id) === String(id); });
  if (!target) throw new Error('Pengguna tidak ditemukan.');
  if (String(target.role).toUpperCase() === 'SUPER_ADMIN') throw new Error('Perubahan peran Super Admin utama harus dilakukan melalui prosedur khusus.');
  return updateById('Users', id, { role: nextRole });
}

function listDues(token) {
  const u = requireAuth(token);
  const rows = readAll('Dues').reverse();
  return ['SUPER_ADMIN','ADMIN','KETUA_RT','BENDAHARA_RT'].indexOf(String(u.role || '').toUpperCase()) !== -1 || String(u.role).toUpperCase() === 'PENGURUS' ? rows : rows.filter(function(d) { return d.userId === u.id; });
}

function saveDue(token, data) {
  requirePermission(token, 'dues.write');
  const target = readAll('Users').find(function(u) { return u.id === data.userId; });
  const row = appendObj('Dues', Object.assign({ id: 'du' + Date.now(), name: target ? target.name : 'Warga' }, data));
  if (data.status === 'PAID') {
    appendObj('Finance', {
      id: 'fi' + Date.now(), type: 'INCOME', category: 'Iuran Warga',
      description: 'Iuran ' + data.month + ' ' + data.year + ' - ' + (target ? target.name : 'Warga'),
      amount: Number(data.amount), date: new Date().toISOString().slice(0, 10),
      method: data.method || 'Tunai', reference: 'IURAN'
    });
  }
  return row;
}

function listFinance(token) {
  requirePermission(token, 'finance.read');
  return readAll('Finance').reverse();
}

function saveFinance(token, data) {
  requirePermission(token, 'finance.write');
  return appendObj('Finance', Object.assign({ id: 'fi' + Date.now() }, data));
}

function reportRole(token) {
  return requireAnyRole(token, ['SUPER_ADMIN','ADMIN','KETUA_RT','SEKRETARIS_RT','BENDAHARA_RT']);
}

function createReport(token, type, period) {
  const actor = reportRole(token);
  const reportType = String(type || '').toUpperCase();
  if (['ASSETS','FINANCE','DUES','ACTIVITIES'].indexOf(reportType) === -1) throw new Error('Jenis laporan tidak valid.');
  const selectedPeriod = String(period || '').trim();
  if (!/^\d{4}(-\d{2})?$/.test(selectedPeriod)) throw new Error('Periode harus berformat YYYY atau YYYY-MM.');
  const settings = getSettingsMap();
  let rows = [];
  let title = '';
  let publicSummary = {};
  if (reportType === 'ASSETS') {
    rows = readAll('Assets').filter(function(x) { return String(x.status || 'ACTIVE') === 'ACTIVE'; });
    title = 'Laporan Inventaris Aset RT';
    const totalValue = rows.reduce(function(a, x) { return a + Number(x.estimatedValue || 0); }, 0);
    publicSummary = { totalItems: rows.reduce(function(a, x) { return a + Number(x.quantity || 0); }, 0), assetTypes: rows.length, estimatedValue: totalValue };
  } else if (reportType === 'FINANCE') {
    rows = readAll('Finance').filter(function(x) { return String(x.date || '').slice(0, selectedPeriod.length) === selectedPeriod; });
    title = 'Laporan Keuangan Kas RT';
    const income = rows.filter(function(x) { return String(x.type).toUpperCase() === 'INCOME'; }).reduce(function(a, x) { return a + Number(x.amount || 0); }, 0);
    const expense = rows.filter(function(x) { return String(x.type).toUpperCase() === 'EXPENSE'; }).reduce(function(a, x) { return a + Number(x.amount || 0); }, 0);
    publicSummary = { transactionCount: rows.length, income: income, expense: expense, balance: income - expense };
  } else if (reportType === 'DUES') {
    rows = readAll('Dues').filter(function(x) { return (String(x.year) + '-' + String(('0' + (['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'].indexOf(String(x.month)) + 1)).slice(-2)) === selectedPeriod) || (String(x.year) === selectedPeriod && selectedPeriod.length === 4); });
    title = 'Laporan Rekapitulasi Iuran Warga';
    const paid = rows.filter(function(x) { return String(x.status).toUpperCase() === 'PAID'; });
    publicSummary = { householdRecords: rows.length, paidCount: paid.length, unpaidCount: rows.length - paid.length, collected: paid.reduce(function(a, x) { return a + Number(x.amount || 0); }, 0) };
  } else {
    rows = readAll('Activities').filter(function(x) { return String(x.date || '').slice(0, selectedPeriod.length) === selectedPeriod; });
    title = 'Laporan Kegiatan Lingkungan RT';
    publicSummary = { activityCount: rows.length };
  }
  if (!rows.length) throw new Error('Tidak ada data untuk jenis laporan dan periode yang dipilih.');
  const reportId = 'rp' + Date.now() + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const snapshot = { rows: rows, settings: { appName: settings.appName || 'PORTAL RT 01 RW 04', rt: settings.rt || 'RT 01 / RW 04 Dusun II', village: settings.village || 'Desa Pegandekan, Kecamatan Kemangkon, Kabupaten Purbalingga' } };
  const requiresTreasurer = reportType === 'FINANCE' || reportType === 'DUES';
  const report = {
    id: reportId, type: reportType, title: title, period: selectedPeriod,
    status: 'PENDING_SECRETARY', createdAt: new Date().toISOString(),
    createdBy: actor.name || actor.id, reviewNote: 'Menunggu pemeriksaan Sekretaris RT',
    secretarySignature: '', treasurerSignature: '', chairmanSignature: '',
    snapshot: JSON.stringify(snapshot), publicSummary: JSON.stringify(publicSummary),
    pdfUrl: '', publishedAt: ''
  };
  appendObj('Reports', report);
  return publicReportShape(report);
}

function listReports(token) {
  reportRole(token);
  return readAll('Reports').reverse().map(function(r) {
    const out = publicReportShape(r);
    out.reviewNote = r.reviewNote || '';
    out.signatures = {
      secretary: parseLetterSignature(r.secretarySignature),
      treasurer: parseLetterSignature(r.treasurerSignature),
      chairman: parseLetterSignature(r.chairmanSignature)
    };
    return out;
  });
}

function reviewReport(token, id, decision, note) {
  const actor = requireAuth(token);
  const role = String(actor.role || 'WARGA').toUpperCase();
  const report = readAll('Reports').find(function(r) { return String(r.id) === String(id); });
  if (!report) throw new Error('Laporan tidak ditemukan.');
  if (['PUBLISHED','REJECTED'].indexOf(String(report.status)) !== -1) throw new Error('Laporan telah selesai diproses.');
  const status = String(report.status || 'PENDING_SECRETARY');
  const needsTreasurer = ['FINANCE','DUES'].indexOf(String(report.type)) !== -1;
  const action = String(decision || '').toUpperCase();
  const stamp = JSON.stringify({ userId: actor.id, name: actor.name || 'Pengurus', role: role, signedAt: new Date().toISOString() });
  let next = status;
  let message = note || '';
  if (action === 'REJECTED') {
    const allowed = (role === 'SEKRETARIS_RT' && status === 'PENDING_SECRETARY') ||
      (role === 'BENDAHARA_RT' && needsTreasurer && status === 'PENDING_TREASURER') ||
      (role === 'KETUA_RT' && status === 'PENDING_CHAIRMAN');
    if (!allowed) throw new Error('Anda tidak berwenang menolak laporan pada tahap ini.');
    next = 'REJECTED';
    message = note || 'Laporan ditolak oleh ' + role;
  } else if (action === 'SIGN') {
    if (role === 'SEKRETARIS_RT' && status === 'PENDING_SECRETARY') {
      updateById('Reports', id, { secretarySignature: stamp });
      next = needsTreasurer ? 'PENDING_TREASURER' : 'PENDING_CHAIRMAN';
      message = needsTreasurer ? 'Diperiksa Sekretaris; menunggu Bendahara RT' : 'Diperiksa Sekretaris; menunggu persetujuan Ketua RT';
    } else if (role === 'BENDAHARA_RT' && needsTreasurer && status === 'PENDING_TREASURER') {
      updateById('Reports', id, { treasurerSignature: stamp });
      next = 'PENDING_CHAIRMAN';
      message = 'Diperiksa Bendahara; menunggu persetujuan Ketua RT';
    } else if (role === 'KETUA_RT' && status === 'PENDING_CHAIRMAN') {
      updateById('Reports', id, { chairmanSignature: stamp });
      next = 'APPROVED_WAITING_PDF';
      message = 'Disetujui Ketua RT; menunggu pembuatan dan pengarsipan PDF final';
    } else {
      throw new Error('Tahap pengesahan belum menjadi kewenangan jabatan Anda.');
    }
  } else {
    throw new Error('Keputusan laporan tidak dikenal.');
  }
  updateById('Reports', id, { status: next, reviewNote: message });
  return { id: id, status: next, reviewNote: message };
}

function attachReportPdf(token, id, dataUrl) {
  requireAnyRole(token, ['SUPER_ADMIN','ADMIN','KETUA_RT']);
  const report = readAll('Reports').find(function(r) { return String(r.id) === String(id); });
  if (!report) throw new Error('Laporan tidak ditemukan.');
  if (String(report.status) !== 'APPROVED_WAITING_PDF') throw new Error('PDF hanya dapat diarsipkan setelah persetujuan Ketua RT.');
  if (!/^data:application\/pdf;base64,/.test(String(dataUrl || ''))) throw new Error('Berkas harus berupa PDF yang valid.');
  const snapshot = JSON.parse(report.snapshot || '{}');
  const fileName = 'Laporan_RT01_' + report.type + '_' + report.period + '_' + report.id + '.pdf';
  const url = saveBase64ToDrive(dataUrl, fileName, 'application/pdf');
  if (!url || url === '#') throw new Error('Google Drive tidak mengembalikan tautan PDF.');
  updateById('Reports', id, { pdfUrl: url, status: 'PUBLISHED', publishedAt: new Date().toISOString(), reviewNote: 'Disahkan, PDF tersimpan di Google Drive, dan diterbitkan pada portal warga.' });
  return { id: id, url: url, status: 'PUBLISHED' };
}

function publicReportShape(report) {
  let summary = {};
  try { summary = typeof report.publicSummary === 'string' ? JSON.parse(report.publicSummary || '{}') : (report.publicSummary || {}); } catch (err) {}
  return {
    id: String(report.id || ''), type: String(report.type || ''), title: String(report.title || ''),
    period: String(report.period || ''), status: String(report.status || ''),
    createdAt: String(report.createdAt || ''), publishedAt: String(report.publishedAt || ''),
    publicSummary: summary, pdfUrl: String(report.pdfUrl || '')
  };
}

function getReportDraft(token, id) {
  reportRole(token);
  const report = readAll('Reports').find(function(r) { return String(r.id) === String(id); });
  if (!report) throw new Error('Laporan tidak ditemukan.');
  let snapshot = {};
  try { snapshot = JSON.parse(report.snapshot || '{}'); } catch (err) {}
  return {
    report: publicReportShape(report),
    snapshot: snapshot,
    signatures: {
      secretary: parseLetterSignature(report.secretarySignature),
      treasurer: parseLetterSignature(report.treasurerSignature),
      chairman: parseLetterSignature(report.chairmanSignature)
    }
  };
}

function getReportPublicDetail(id) {
  const report = readAll('Reports').find(function(r) { return String(r.id) === String(id) && String(r.status) === 'PUBLISHED'; });
  if (!report) throw new Error('Laporan publik tidak ditemukan atau belum diterbitkan.');
  const shape = publicReportShape(report);
  shape.signatures = {
    secretary: parseLetterSignature(report.secretarySignature),
    treasurer: parseLetterSignature(report.treasurerSignature),
    chairman: parseLetterSignature(report.chairmanSignature)
  };
  return shape;
}

function exportModule(token, modName) {
  const actor = requireAuth(token);
  const role = String(actor.role || '').toUpperCase() === 'PENGURUS' ? 'ADMIN' : String(actor.role || '').toUpperCase();
  const allowedExports = {
    SUPER_ADMIN: ['users','letters','finance','dues','assets','borrowings','activities','ronda','announcements'],
    ADMIN: ['users','letters','finance','dues','assets','borrowings','activities','ronda','announcements'],
    KETUA_RT: ['users','letters','finance','dues','assets','borrowings','activities','ronda','announcements'],
    BENDAHARA_RT: ['finance','dues'],
    SEKRETARIS_RT: ['letters','activities','ronda','announcements'],
    KEPALA_DUSUN: ['activities','ronda','announcements']
  };
  if (!(allowedExports[role] || []).includes(String(modName || '').toLowerCase())) throw new Error('Anda tidak memiliki izin mengekspor modul ini.');
  const map = {
    users: 'Users', letters: 'Letters', finance: 'Finance', dues: 'Dues',
    assets: 'Assets', borrowings: 'Borrowings', activities: 'Activities',
    ronda: 'Ronda', announcements: 'Announcements'
  };
  const sheetName = map[String(modName || '').toLowerCase()];
  if (!sheetName) throw new Error('Modul ekspor tidak valid.');
  const rows = readAll(sheetName);
  if (!rows.length) throw new Error('Data kosong.');
  const headers = Object.keys(rows[0]).filter(function(h) { return h !== 'password'; });
  const lines = [headers.join(',')];
  rows.forEach(function(r) {
    const line = headers.map(function(h) {
      const val = r[h] !== undefined && r[h] !== null ? String(r[h]) : '';
      return '"' + val.replace(/"/g, '""') + '"';
    }).join(',');
    lines.push(line);
  });
  const csv = lines.join('\n');
  const fileName = 'RT01_RW04_Pegandekan_' + modName + '_' + new Date().toISOString().slice(0, 10) + '.csv';
  const folder = getOrCreateDriveFolder();
  const file = folder.createFile(fileName, csv, MimeType.CSV);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { name: fileName, url: file.getDownloadUrl() };
}

function getSettings(token) {
  requireAnyRole(token, ['SUPER_ADMIN','ADMIN']);
  return getSettingsMap();
}

function saveSettings(token, data) {
  const admin = requireAnyRole(token, ['SUPER_ADMIN','ADMIN']);
  if (['SUPER_ADMIN', 'ADMIN'].indexOf(String(admin.role).toUpperCase()) === -1) throw new Error('Hanya Super Admin atau Admin yang dapat mengubah pengaturan.');
  const sh = getSheet('Settings');
  const values = sh.getDataRange().getValues();
  Object.keys(data).forEach(function(k) {
    let found = false;
    for (let r = 1; r < values.length; r++) {
      if (values[r][0] === k) {
        sh.getRange(r + 1, 2).setValue(data[k]);
        found = true;
        break;
      }
    }
    if (!found) sh.appendRow([k, data[k]]);
  });
  return true;
}

function getNotifications(token) {
  const u = requireAuth(token);
  return readAll('Notifications').filter(function(n) { return n.userId === 'ALL' || String(n.userId) === String(u.id); }).reverse();
}

function markNotificationRead(token, id) {
  const u = requireAuth(token);
  const target = readAll('Notifications').find(function(n) { return String(n.id) === String(id); });
  if (!target || (target.userId !== 'ALL' && String(target.userId) !== String(u.id))) throw new Error('Notifikasi tidak ditemukan atau bukan milik akun Anda.');
  return updateById('Notifications', id, { read: 'TRUE' });
}

function logout() {
  return true;
}
