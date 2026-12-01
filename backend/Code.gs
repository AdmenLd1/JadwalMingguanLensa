/************************************************************
 * JADWAL MINGGUAN PEGAWAI
 * PUSKESMAS LENDAH I
 * Google Apps Script + Google Spreadsheet
 *
 * DATABASE:
 *   MENU
 *   PENGUMUMAN
 *
 * + AI AGENT API (doPost: read + write)
 ************************************************************/

const SPREADSHEET_ID_PROP = 'SPREADSHEET_ID';

const SHEET_MENU = 'MENU';
const SHEET_ANNOUNCEMENT = 'PENGUMUMAN';
const SHEET_AGENDA = 'AGENDA';

const ADMIN_PASSWORD_PROP = 'ADMIN_PASSWORD';

// =====================================================
// AI AGENT API CONFIG
// =====================================================

const AGENT_API_KEY_PROP = 'AGENT_API_KEY';


// =====================================================
// WEB APP
// =====================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Bridge')
    .setTitle('Jadwal Mingguan Bridge')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// =====================================================
// DATABASE
// =====================================================

function getDatabase_() {
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_ID_PROP);
  if (!spreadsheetId) {
    throw new Error(
      'Script Property SPREADSHEET_ID belum diisi.'
    );
  }

  return SpreadsheetApp.openById(spreadsheetId);
}


function getMenuSheet_() {
  const ss = getDatabase_();
  let sheet = ss.getSheetByName(SHEET_MENU);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_MENU);

    sheet.getRange(1, 1, 1, 6).setValues([[
      'ID',
      'NAMA BUTTON',
      'LINK TUJUAN',
      'IKON',
      'URUTAN',
      'AKTIF'
    ]]);

    formatHeader_(sheet, 6);
  }

  return sheet;
}


function getAnnouncementSheet_() {
  const ss = getDatabase_();
  let sheet = ss.getSheetByName(SHEET_ANNOUNCEMENT);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_ANNOUNCEMENT);

    sheet.getRange(1, 1, 1, 3).setValues([[
      'ID',
      'PENGUMUMAN',
      'AKTIF'
    ]]);

    formatHeader_(sheet, 3);

    sheet.getRange(2, 1, 1, 3).setValues([[
      'ANN-001',
      'Selamat datang di Portal Jadwal Mingguan Pegawai Puskesmas Lendah I. Pastikan selalu memeriksa informasi terbaru.',
      true
    ]]);
  }

  return sheet;
}


function getAgendaSheet_() {
  const ss = getDatabase_();
  let sheet = ss.getSheetByName(SHEET_AGENDA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_AGENDA);
    sheet.getRange(1, 1, 1, 11).setValues([[
      'ID', 'JUDUL AGENDA', 'TANGGAL', 'WAKTU', 'LOKASI', 'KETERANGAN', 'AKTIF', 'DIPERBARUI',
      'DISPOSISI', 'LINK', 'NB'
    ]]);
    formatHeader_(sheet, 11);
    return sheet;
  }

  // Migrasi ringan dan aman untuk sheet AGENDA yang sudah ada:
  // kolom A:H tidak dipindah / dihapus / ditulis ulang; hanya tambahkan kolom baru jika belum ada.
  if (sheet.getMaxColumns() < 11) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 11 - sheet.getMaxColumns());
  }
  const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 11)).getDisplayValues()[0];
  const additions = [
    { name: 'DISPOSISI', col: 9 },
    { name: 'LINK', col: 10 },
    { name: 'NB', col: 11 }
  ];
  let headerChanged = false;
  additions.forEach(function(item) {
    const existingIndex = headers.findIndex(function(value) {
      return String(value || '').trim().toUpperCase() === item.name;
    });
    if (existingIndex === -1 && !String(headers[item.col - 1] || '').trim()) {
      sheet.getRange(1, item.col).setValue(item.name);
      headers[item.col - 1] = item.name;
      headerChanged = true;
    }
  });
  // Format kolom header baru hanya saat migrasi; baca agenda rutin tidak memformat ulang seluruh sheet.
  if (headerChanged) {
    sheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#dff5fb');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatHeader_(sheet, columns) {
  sheet.getRange(1, 1, 1, columns)
    .setFontWeight('bold')
    .setBackground('#dff5fb');

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, columns);
}


// =====================================================
// SETUP DATABASE - JALANKAN SEKALI
// =====================================================

function setupDatabase() {
  const menuSheet = getMenuSheet_();
  const announcementSheet = getAnnouncementSheet_();

  if (menuSheet.getLastRow() === 1) {
    menuSheet.getRange(2, 1, 5, 6).setValues([
      [
        'BTN-001',
        'JADWAL PEGAWAI MINGGUAN',
        'https://docs.google.com/',
        'calendar',
        1,
        true
      ],
      [
        'BTN-002',
        'JADWAL PETUGAS APEL PAGI',
        'https://docs.google.com/',
        'users',
        2,
        true
      ],
      [
        'BTN-003',
        'JADWAL PETUGAS LOKMIN BULANAN',
        'https://docs.google.com/',
        'users',
        3,
        true
      ],
      [
        'BTN-004',
        'JADWAL PETUGAS KORVE',
        'https://docs.google.com/',
        'leaf',
        4,
        true
      ],
      [
        'BTN-005',
        'DOKUMENTASI KORVE 2026',
        'https://drive.google.com/',
        'folder',
        5,
        true
      ]
    ]);
  }

  return 'Database MENU dan PENGUMUMAN berhasil disiapkan.';
}


// =====================================================
// MENU - PUBLIC
// =====================================================

function getMenus() {
  const sheet = getMenuSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 6)
    .getValues()
    .map(function(row) {
      return {
        id: String(row[0] || ''),
        title: String(row[1] || ''),
        link: String(row[2] || ''),
        icon: String(row[3] || 'link'),
        order: Number(row[4] || 9999),
        active: row[5] === true ||
                String(row[5]).toLowerCase() === 'true'
      };
    })
    .filter(function(item) {
      return item.id && item.title && item.link && item.active;
    })
    .sort(function(a, b) {
      return a.order - b.order;
    });
}


// =====================================================
// PENGUMUMAN - PUBLIC
// =====================================================

function getAnnouncement() {
  const sheet = getAnnouncementSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return {
      id: 'ANN-001',
      text: '',
      active: false
    };
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();

  const active = rows.find(function(row) {
    return String(row[0] || '') &&
      String(row[1] || '').trim() &&
      (row[2] === true ||
       String(row[2]).toLowerCase() === 'true');
  });

  if (!active) {
    return {
      id: 'ANN-001',
      text: '',
      active: false
    };
  }

  return {
    id: String(active[0]),
    text: String(active[1]),
    active: true
  };
}


// =====================================================
// AGENDA TERBARU - PUBLIC + ADMIN
// =====================================================

/**
 * Normalisasi nilai waktu dari Google Sheets menjadi HH:mm.
 * Sel berformat jam kadang dikembalikan sebagai objek Date dengan tanggal dasar 1899;
 * jangan mengubahnya menjadi String(Date) karena menghasilkan teks panjang di UI/API.
 */
function normalizeAgendaTime_(rawTime) {
  if (rawTime instanceof Date && !isNaN(rawTime.getTime())) {
    return Utilities.formatDate(rawTime, 'Asia/Jakarta', 'HH:mm');
  }

  const value = String(rawTime || '').trim();
  if (!value) return '';
  if (/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(value)) return value;

  // Backward compatibility for old Date-to-string values such as
  // "Sat Dec 30 1899 08:30:00 GMT+0700 (Waktu Indonesia Barat)".
  const match = value.match(/\b([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?\b/);
  if (match) return String(Number(match[1])).padStart(2, '0') + ':' + match[2];

  return value;
}

function agendaRowToObject_(row) {
  const rawDate = row[2];
  let date = '';
  if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
    date = Utilities.formatDate(rawDate, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  } else if (rawDate) {
    date = String(rawDate).trim();
  }
  const rawUpdated = row[7];
  const keterangan = String(row[5] || '');
  return {
    id: String(row[0] || ''),
    title: String(row[1] || ''),
    date: date,
    time: normalizeAgendaTime_(row[3]),
    location: String(row[4] || ''),
    // description dipertahankan sebagai alias untuk kompatibilitas dengan data/API lama.
    description: keterangan,
    keterangan: keterangan,
    active: row[6] === true || String(row[6]).toLowerCase() === 'true',
    updatedAt: rawUpdated instanceof Date ? rawUpdated.toISOString() : String(rawUpdated || ''),
    disposisi: String(row[8] || ''),
    link: String(row[9] || ''),
    nb: String(row[10] || '')
  };
}

function getLatestAgendas() {
  const sheet = getAgendaSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 11).getValues()
    .map(agendaRowToObject_)
    .filter(function(item) { return item.id && item.title && item.active; })
    .sort(function(a, b) {
      // Agenda mendatang ditampilkan lebih dahulu; agenda lampau terbaru menyusul.
      if (!a.date && !b.date) return 0;
      if (!a.date) return 1;
      if (!b.date) return -1;
      const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
      const aFuture = a.date >= today;
      const bFuture = b.date >= today;
      if (aFuture && !bFuture) return -1;
      if (!aFuture && bFuture) return 1;
      return aFuture ? a.date.localeCompare(b.date) : b.date.localeCompare(a.date);
    })
    .slice(0, 20);
}

function getAllAgendas(password) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const sheet = getAgendaSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 11).getValues()
    .map(agendaRowToObject_)
    .filter(function(item) { return item.id; })
    .sort(function(a, b) {
      if (!a.date && !b.date) return 0;
      if (!a.date) return 1;
      if (!b.date) return -1;
      return a.date.localeCompare(b.date);
    });
}

/** Validasi tanggal ISO yyyy-MM-dd dan pastikan tanggal kalender benar-benar ada. */
function validateAgendaDate_(value) {
  const date = String(value || '').trim();
  if (!date) throw new Error('Tanggal agenda wajib dipilih.');

  const match = date.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) throw new Error('Format tanggal tidak valid. Pilih tanggal melalui pemilih tanggal (YYYY-MM-DD).');

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const check = new Date(Date.UTC(year, month - 1, day));
  if (check.getUTCFullYear() !== year ||
      check.getUTCMonth() !== month - 1 ||
      check.getUTCDate() !== day) {
    throw new Error('Tanggal agenda tidak valid. Periksa kembali tanggal yang dipilih.');
  }
  return date;
}

/** Waktu agenda disimpan sebagai HH:mm agar konsisten untuk UI dan AI Agent API. */
function validateAgendaTime_(value) {
  const time = String(value || '').trim();
  if (!time) throw new Error('Waktu agenda wajib dipilih.');
  if (!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(time)) {
    throw new Error('Format waktu tidak valid. Pilih waktu dengan format HH:mm, misalnya 08:30.');
  }
  return time;
}

function validateAgendaLink_(value) {
  const link = String(value || '').trim();
  if (!link) return '';
  if (!/^https?:\/\/[^\s<>"']+$/i.test(link)) {
    throw new Error('Link opsional harus berupa URL lengkap yang diawali http:// atau https://.');
  }
  return link;
}

function saveAgenda(password, data) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  if (!data) throw new Error('Data agenda tidak ditemukan.');
  const title = String(data.title || '').trim();
  const date = validateAgendaDate_(data.date);
  const time = validateAgendaTime_(data.time);
  const location = String(data.location || '').trim();
  // Terima keterangan (baru) maupun description (field lama/API lama).
  const rawKeterangan = data.keterangan !== undefined && data.keterangan !== null ? data.keterangan : data.description;
  const keterangan = String(rawKeterangan || '').trim();
  const disposisi = Array.isArray(data.disposisi) ? data.disposisi.map(function(x){return String(x||'').trim();}).filter(Boolean).join(', ') : String(data.disposisi || '').trim();
  const link = validateAgendaLink_(data.link);
  const nb = String(data.nb || '').trim();
  const active = data.active !== false;
  if (!title) throw new Error('Judul agenda wajib diisi.');

  const sheet = getAgendaSheet_();
  const id = String(data.id || '') || ('AGD-' + Utilities.getUuid().slice(0, 8).toUpperCase());
  // Simpan tanggal pada tengah hari untuk mengurangi risiko perubahan hari akibat zona waktu.
  const dateValue = new Date(date + 'T12:00:00');
  const row = [id, title, dateValue, time, location, keterangan, active, new Date(), disposisi, link, nb];
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const index = ids.indexOf(id);
    if (index !== -1) {
      sheet.getRange(index + 2, 1, 1, 11).setValues([row]);
      return { success: true, message: 'Agenda berhasil diperbarui.' };
    }
  }
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, 11).setValues([row]);
  return { success: true, message: 'Agenda berhasil ditambahkan.' };
}

function deleteAgenda(password, id) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const sheet = getAgendaSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error('Belum ada agenda.');
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
  const index = ids.indexOf(String(id));
  if (index === -1) throw new Error('Agenda tidak ditemukan.');
  sheet.deleteRow(index + 2);
  return { success: true, message: 'Agenda berhasil dihapus.' };
}


// =====================================================
// ADMIN AUTH
// =====================================================

function getAdminPassword_() {
  const value = PropertiesService.getScriptProperties().getProperty(ADMIN_PASSWORD_PROP);
  if (!value) throw new Error('Script Property ADMIN_PASSWORD belum diisi.');
  return value;
}

function checkAdmin(password) {
  const savedPassword = PropertiesService.getScriptProperties().getProperty(ADMIN_PASSWORD_PROP);
  return !!savedPassword && String(password || '') === savedPassword;
}


// =====================================================
// ADMIN - ALL MENU
// =====================================================

function getAllMenus(password) {
  if (!checkAdmin(password)) {
    throw new Error('Password admin salah.');
  }

  const sheet = getMenuSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 6)
    .getValues()
    .map(function(row) {
      return {
        id: String(row[0] || ''),
        title: String(row[1] || ''),
        link: String(row[2] || ''),
        icon: String(row[3] || 'link'),
        order: Number(row[4] || 9999),
        active: row[5] === true ||
                String(row[5]).toLowerCase() === 'true'
      };
    })
    .filter(function(item) {
      return item.id;
    })
    .sort(function(a, b) {
      return a.order - b.order;
    });
}


// =====================================================
// ADMIN - SIMPAN / EDIT MENU
// =====================================================

function saveMenu(password, data) {
  if (!checkAdmin(password)) {
    throw new Error('Password admin salah.');
  }

  if (!data) throw new Error('Data menu tidak ditemukan.');

  const title = String(data.title || '').trim();
  const link = String(data.link || '').trim();

  if (!title) throw new Error('Nama Button / Menu wajib diisi.');
  if (!link) throw new Error('Link tujuan wajib diisi.');

  if (!/^https?:\/\//i.test(link)) {
    throw new Error('Link harus diawali https:// atau http://');
  }

  const sheet = getMenuSheet_();

  const id = String(data.id || '') ||
    ('BTN-' + Utilities.getUuid().slice(0, 8).toUpperCase());

  const rowData = [[
    id,
    title,
    link,
    String(data.icon || 'link'),
    Number(data.order || 999),
    data.active !== false
  ]];

  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1)
      .getValues()
      .flat()
      .map(String);

    const index = ids.indexOf(id);

    if (index !== -1) {
      sheet.getRange(index + 2, 1, 1, 6).setValues(rowData);

      return {
        success: true,
        message: 'Button berhasil diperbarui.'
      };
    }
  }

  sheet.getRange(sheet.getLastRow() + 1, 1, 1, 6)
    .setValues(rowData);

  return {
    success: true,
    message: 'Button berhasil ditambahkan.'
  };
}


// =====================================================
// ADMIN - HAPUS MENU
// =====================================================

function deleteMenu(password, id) {
  if (!checkAdmin(password)) {
    throw new Error('Password admin salah.');
  }

  const sheet = getMenuSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) throw new Error('Belum ada menu.');

  const ids = sheet.getRange(2, 1, lastRow - 1, 1)
    .getValues()
    .flat()
    .map(String);

  const index = ids.indexOf(String(id));

  if (index === -1) {
    throw new Error('Button tidak ditemukan.');
  }

  sheet.deleteRow(index + 2);

  return {
    success: true,
    message: 'Button berhasil dihapus.'
  };
}


// =====================================================
// ADMIN - PENGUMUMAN
// =====================================================

function getAnnouncementAdmin(password) {
  if (!checkAdmin(password)) {
    throw new Error('Password admin salah.');
  }

  return getAnnouncement();
}


function saveAnnouncement(password, data) {
  if (!checkAdmin(password)) {
    throw new Error('Password admin salah.');
  }

  const text = String((data && data.text) || '').trim();
  const active = data && data.active !== false;

  if (!text) {
    throw new Error('Isi pengumuman wajib diisi.');
  }

  const sheet = getAnnouncementSheet_();
  const lastRow = sheet.getLastRow();

  // Pastikan hanya satu pengumuman aktif.
  if (lastRow >= 2) {
    sheet.getRange(2, 3, lastRow - 1, 1).setValue(false);
  }

  const id = String((data && data.id) || '') || 'ANN-001';

  const rows = sheet.getRange(
    2,
    1,
    Math.max(sheet.getLastRow() - 1, 1),
    3
  ).getValues();

  let found = -1;

  if (sheet.getLastRow() >= 2) {
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === id) {
        found = i + 2;
        break;
      }
    }
  }

  if (found !== -1) {
    sheet.getRange(found, 1, 1, 3)
      .setValues([[id, text, active]]);
  } else {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, 3)
      .setValues([[id, text, active]]);
  }

  return {
    success: true,
    message: 'Pengumuman berhasil disimpan.'
  };
}


// =====================================================
// AI AGENT API — READ + WRITE
// Semua request wajib membawa AGENT_API_KEY yang disimpan
// di Project Settings > Script Properties.
// =====================================================

/**
 * Endpoint AI Agent.
 * POST JSON contoh:
 * {
 *   "apiKey": "ISI_API_KEY",
 *   "action": "add_menu",
 *   "data": {"title":"Jadwal Rapat", "link":"https://...", "icon":"calendar", "order":1, "active":true}
 * }
 * API key adalah otorisasi untuk seluruh action, termasuk penulisan.
 * Password admin portal tidak perlu dikirim oleh AI Agent.
 */
function doPost(e) {
  var requestId = 'req_' + Date.now() + '_' + Math.random().toString(36).slice(2, 8);

  try {
    var payload = parseAgentPost_(e);
    var apiKey = String(
      payload.apiKey || payload.api_key ||
      (e && e.parameter && (e.parameter.apiKey || e.parameter.api_key)) || ''
    ).trim();
    var savedKey = PropertiesService.getScriptProperties().getProperty(AGENT_API_KEY_PROP);

    if (!savedKey) {
      return agentResponse_(false,
        'API belum dikonfigurasi. Buat AGENT_API_KEY pada Script Properties.',
        { configurationRequired: 'AGENT_API_KEY' }, requestId);
    }
    if (!apiKey || apiKey !== savedKey) {
      return agentResponse_(false, 'API Key tidak valid.', null, requestId);
    }

    var rawAction = String(payload.action || payload.command || '').trim().toLowerCase();
    var action = normalizeAgentAction_(rawAction);
    if (!action) {
      return agentResponse_(false, 'Action wajib diisi.',
        { availableActions: getAgentAvailableActions_() }, requestId);
    }

    return handleAgentAction_(action, payload, requestId);
  } catch (err) {
    return agentResponse_(false,
      err && err.message ? String(err.message) : 'Terjadi kesalahan pada API.',
      null, requestId);
  }
}

/**
 * Membaca JSON POST. Jika request memakai form parameters, gunakan e.parameter.
 */
function parseAgentPost_(e) {
  if (e && e.postData && e.postData.contents) {
    var raw = String(e.postData.contents || '').trim();
    if (raw) {
      try {
        var parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) return parsed;
        throw new Error('Body JSON harus berupa object.');
      } catch (err) {
        // Fallback ke form parameters bila body bukan JSON yang valid.
        if (e.parameter) return e.parameter;
        throw new Error('Body request bukan JSON yang valid.');
      }
    }
  }
  if (e && e.parameter) return e.parameter;
  return {};
}

/** Action aliases memudahkan agent yang mengirim variasi nama action. */
function normalizeAgentAction_(action) {
  var normalized = String(action || '').replace(/[\s-]+/g, '_');
  var aliases = {
    'getmenus': 'get_menus',
    'getallmenus': 'get_all_menus',
    'addmenu': 'add_menu',
    'updatemenu': 'update_menu',
    'savemenu': 'save_menu',
    'deletemenu': 'delete_menu',
    'getannouncement': 'get_announcement',
    'saveannouncement': 'save_announcement',
    'updateannouncement': 'update_announcement',
    'deleteannouncement': 'disable_announcement',
    'disableannouncement': 'disable_announcement',
    'getagendas': 'get_agendas',
    'getlatestagendas': 'get_agendas',
    'getallagendas': 'get_all_agendas',
    'addagenda': 'add_agenda',
    'updateagenda': 'update_agenda',
    'saveagenda': 'save_agenda',
    'deleteagenda': 'delete_agenda',
    'getdata': 'get_data',
    'getquickaccess': 'get_quick_access',
    'savequickaccess': 'save_quick_access',
    'deletequickaccess': 'delete_quick_access',
    'getpresenciactivities': 'get_presensi_activities',
    'addpresenciactivity': 'add_presensi_activity',
    'updatepresenciactivity': 'update_presensi_activity'
  };
  return aliases[normalized] || normalized;
}

function getAgentAvailableActions_() {
  return [
    'ping', 'get_menus', 'get_all_menus', 'get_announcement', 'get_data',
    'add_menu', 'update_menu', 'save_menu', 'delete_menu',
    'save_announcement', 'update_announcement', 'disable_announcement',
    'get_agendas', 'get_all_agendas', 'add_agenda', 'update_agenda',
    'save_agenda', 'delete_agenda',
    'get_quick_access', 'save_quick_access', 'delete_quick_access',
    'get_presensi_activities', 'add_presensi_activity', 'update_presensi_activity'
  ];
}

/**
 * Gunakan payload.data bila dikirim sebagai object / JSON string.
 * Atau terima field action langsung di level teratas.
 * API key/action tidak pernah diteruskan sebagai data bisnis.
 */
function agentActionData_(payload) {
  payload = payload || {};
  var raw = payload.data;
  var data;

  if (typeof raw === 'string' && raw.trim()) {
    try {
      data = JSON.parse(raw);
    } catch (err) {
      throw new Error('Field data harus berupa object JSON yang valid.');
    }
  } else if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
    data = raw;
  } else {
    data = {};
    Object.keys(payload).forEach(function(key) {
      if (['apiKey', 'api_key', 'action', 'command', 'data'].indexOf(key) === -1) {
        data[key] = payload[key];
      }
    });
  }

  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new Error('Field data harus berupa object.');
  }
  data = Object.assign({}, data);

  // Terima nama ID alternatif dari berbagai AI Agent.
  if (!data.id) {
    data.id = data.menuId || data.menu_id || data.agendaId || data.agenda_id ||
      data.announcementId || data.announcement_id || '';
  }

  // Form-encoded requests dapat mengirim boolean sebagai string.
  if (Object.prototype.hasOwnProperty.call(data, 'active')) {
    data.active = agentBoolean_(data.active);
  }
  return data;
}

function agentBoolean_(value) {
  if (value === true || value === 1) return true;
  if (value === false || value === 0 || value === null) return false;
  var s = String(value).trim().toLowerCase();
  if (['true', '1', 'yes', 'ya', 'aktif', 'on'].indexOf(s) !== -1) return true;
  if (['false', '0', 'no', 'tidak', 'nonaktif', 'off', ''].indexOf(s) !== -1) return false;
  return Boolean(value);
}

function agentRequiredId_(data, label) {
  var id = String((data && data.id) || '').trim();
  if (!id) throw new Error('ID ' + label + ' wajib diisi untuk tindakan ini.');
  return id;
}

/** Router: seluruh write action hanya tercapai setelah API key tervalidasi di doPost. */
function handleAgentAction_(action, payload, requestId) {
  var data;

  switch (action) {
    case 'ping':
      return agentResponse_(true, 'API Jadwal Mingguan Pegawai aktif.', {
        app: 'Jadwal Mingguan Pegawai',
        organization: 'Puskesmas Lendah I',
        status: 'online',
        access: 'read_write'
      }, requestId);

    case 'get_menus': {
      var menus = getMenus();
      return agentResponse_(true, 'Data menu aktif berhasil diambil.',
        { menus: menus, total: menus.length }, requestId);
    }

    case 'get_all_menus': {
      // API key sudah diverifikasi server; panggil fungsi admin lama tanpa mengirim password dari client.
      var allMenus = getAllMenus(getAdminPassword_());
      return agentResponse_(true, 'Semua data menu berhasil diambil.',
        { menus: allMenus, total: allMenus.length }, requestId);
    }

    case 'get_announcement':
      return agentResponse_(true, 'Data pengumuman berhasil diambil.',
        { announcement: getAnnouncement() }, requestId);

    case 'get_data': {
      var portalMenus = getMenus();
      var portalAnnouncement = getAnnouncement();
      var portalAgendas = getLatestAgendas();
      return agentResponse_(true, 'Data portal berhasil diambil.', {
        app: 'Jadwal Mingguan Pegawai',
        organization: 'Puskesmas Lendah I',
        menus: portalMenus,
        totalMenus: portalMenus.length,
        announcement: portalAnnouncement,
        agendas: portalAgendas,
        totalAgendas: portalAgendas.length
      }, requestId);
    }

    case 'add_menu': {
      data = agentActionData_(payload);
      // Add selalu membuat ID baru, agar tak bisa tanpa sengaja menimpa menu lama.
      delete data.id;
      var addedMenu = saveMenu(getAdminPassword_(), data);
      return agentResponse_(true, addedMenu.message || 'Menu berhasil ditambahkan.',
        addedMenu, requestId);
    }

    case 'update_menu': {
      data = agentActionData_(payload);
      data.id = agentRequiredId_(data, 'menu');
      var updatedMenu = saveMenu(getAdminPassword_(), data);
      return agentResponse_(true, updatedMenu.message || 'Menu berhasil diperbarui.',
        updatedMenu, requestId);
    }

    case 'save_menu': {
      data = agentActionData_(payload);
      var savedMenu = saveMenu(getAdminPassword_(), data);
      return agentResponse_(true, savedMenu.message || 'Menu berhasil disimpan.',
        savedMenu, requestId);
    }

    case 'delete_menu': {
      data = agentActionData_(payload);
      var menuId = agentRequiredId_(data, 'menu');
      var deletedMenu = deleteMenu(getAdminPassword_(), menuId);
      return agentResponse_(true, deletedMenu.message || 'Menu berhasil dihapus.',
        deletedMenu, requestId);
    }

    case 'save_announcement':
    case 'update_announcement': {
      data = agentActionData_(payload);
      var savedAnnouncement = saveAnnouncement(getAdminPassword_(), data);
      return agentResponse_(true,
        savedAnnouncement.message || 'Pengumuman berhasil disimpan.',
        savedAnnouncement, requestId);
    }

    case 'disable_announcement': {
      // Nonaktifkan, bukan hapus permanen, agar teks sebelumnya tetap tersimpan.
      var announcementSheet = getAnnouncementSheet_();
      var annLastRow = announcementSheet.getLastRow();
      if (annLastRow >= 2) {
        announcementSheet.getRange(2, 3, annLastRow - 1, 1).setValue(false);
      }
      return agentResponse_(true, 'Pengumuman dinonaktifkan. Teks lama tetap disimpan.',
        { active: false }, requestId);
    }

    case 'get_agendas': {
      var agendas = getLatestAgendas();
      return agentResponse_(true, 'Agenda aktif terbaru berhasil diambil.',
        { agendas: agendas, total: agendas.length }, requestId);
    }

    case 'get_all_agendas': {
      var allAgendas = getAllAgendas(getAdminPassword_());
      return agentResponse_(true, 'Semua agenda berhasil diambil.',
        { agendas: allAgendas, total: allAgendas.length }, requestId);
    }

    case 'add_agenda': {
      data = agentActionData_(payload);
      delete data.id;
      var addedAgenda = saveAgenda(getAdminPassword_(), data);
      return agentResponse_(true, addedAgenda.message || 'Agenda berhasil ditambahkan.',
        addedAgenda, requestId);
    }

    case 'update_agenda': {
      data = agentActionData_(payload);
      data.id = agentRequiredId_(data, 'agenda');
      var updatedAgenda = saveAgenda(getAdminPassword_(), data);
      return agentResponse_(true, updatedAgenda.message || 'Agenda berhasil diperbarui.',
        updatedAgenda, requestId);
    }

    case 'save_agenda': {
      data = agentActionData_(payload);
      var savedAgenda = saveAgenda(getAdminPassword_(), data);
      return agentResponse_(true, savedAgenda.message || 'Agenda berhasil disimpan.',
        savedAgenda, requestId);
    }

    case 'delete_agenda': {
      data = agentActionData_(payload);
      var agendaId = agentRequiredId_(data, 'agenda');
      var deletedAgenda = deleteAgenda(getAdminPassword_(), agendaId);
      return agentResponse_(true, deletedAgenda.message || 'Agenda berhasil dihapus.',
        deletedAgenda, requestId);
    }

    case 'get_quick_access': {
      var quickAccess = getQuickAccessMenus();
      return agentResponse_(true, 'Daftar Akses Cepat berhasil diambil.', {menus:quickAccess,total:quickAccess.length}, requestId);
    }

    case 'save_quick_access': {
      data = agentActionData_(payload);
      var quickSaved = saveQuickAccessMenu(getAdminPassword_(), data);
      return agentResponse_(true, quickSaved.message, quickSaved, requestId);
    }

    case 'delete_quick_access': {
      data = agentActionData_(payload);
      var quickId = agentRequiredId_(data, 'akses cepat');
      var quickDeleted = deleteQuickAccessMenu(getAdminPassword_(), quickId);
      return agentResponse_(true, quickDeleted.message, quickDeleted, requestId);
    }

    case 'get_presensi_activities': {
      var presensiData = getPresensiApiSummary_();
      return agentResponse_(true, 'Kegiatan presensi aktif berhasil diambil.', presensiData, requestId);
    }

    case 'add_presensi_activity':
    case 'update_presensi_activity': {
      data = agentActionData_(payload);
      if (action === 'add_presensi_activity') delete data.id;
      if (action === 'update_presensi_activity') data.id = agentRequiredId_(data, 'kegiatan presensi');
      var presensiSaved = savePresensiActivity(getAdminPassword_(), data);
      return agentResponse_(true, presensiSaved.message, presensiSaved, requestId);
    }

    default:
      return agentResponse_(false, 'Action tidak dikenal: ' + action,
        { availableActions: getAgentAvailableActions_() }, requestId);
  }
}

/** Format respons standar agar AI Agent mudah membaca hasil. */
function agentResponse_(success, message, data, requestId) {
  return ContentService
    .createTextOutput(JSON.stringify({
      success: Boolean(success),
      message: String(message || ''),
      requestId: String(requestId || ''),
      timestamp: new Date().toISOString(),
      data: data === undefined ? null : data
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// =====================================================
// MODUL AKSES CEPAT: PRESENSI KEGIATAN & SUKET TURUN JAGA
// Modul ini berada dalam Web App JADWAL_LENSA.ID yang sama.
// Data operasional menggunakan sheet terpisah pada database portal.
// Master pegawai hanya dibaca dari spreadsheet sumber.
// =====================================================

const MASTER_EMPLOYEE_SPREADSHEET_ID_PROP = 'MASTER_EMPLOYEE_SPREADSHEET_ID';
const SUKET_TEMPLATE_FILE_ID_PROP = 'SUKET_TEMPLATE_FILE_ID';
const SHEET_QUICK_ACCESS = 'AKSES_CEPAT';
const SHEET_TJ_ACTIVITIES = 'TJ_KEGIATAN';
const SHEET_TJ_ATTENDANCE = 'TJ_PRESENSI';
const SHEET_TJ_AUDIT = 'TJ_LOG_AKTIVITAS';
const TJ_ROOT_FOLDER_PROP = 'TJ_PRESENSI_ROOT_FOLDER_ID';
const TJ_PHOTO_FOLDER_PROP = 'TJ_PRESENSI_PHOTO_FOLDER_ID';
const TJ_SIGNATURE_FOLDER_PROP = 'TJ_PRESENSI_SIGNATURE_FOLDER_ID';
const TJ_DOC_FOLDER_PROP = 'TJ_SUKET_DOC_FOLDER_ID';
const TJ_PDF_FOLDER_PROP = 'TJ_SUKET_PDF_FOLDER_ID';
const TJ_NATIVE_TEMPLATE_PROP = 'SUKET_NATIVE_TEMPLATE_ID';
const TJ_ALLOWED_IMAGE_TYPES = ['image/jpeg', 'image/png', 'image/webp'];
const TJ_MAX_IMAGE_BYTES = 5 * 1024 * 1024;

const TJ_ACTIVITY_HEADERS = [
  'ID','JUDUL','TANGGAL','LOKASI','WAKTU_MULAI','WAKTU_SELESAI',
  'WAKTU_SELESAI_BELUM_DITENTUKAN','PENYELENGGARA','PENANGGUNG_JAWAB',
  'KETERANGAN','CATATAN_INTERNAL','STATUS','DIBUAT_PADA','DIPERBARUI_PADA','PENGUSUL_NAMA','PENGUSUL_KEY'
];
const TJ_ATTENDANCE_HEADERS = [
  'ID','ID_KEGIATAN','NAMA_KEGIATAN','KUNCI_PEGAWAI','NAMA','NIP','INSTANSI',
  'JENIS_KELAMIN','EMAIL','NOMOR_HP','JABATAN','PANGKAT_GOLONGAN',
  'TANDA_TANGAN_FILE_ID','DOKUMENTASI_FILE_ID','WAKTU_KIRIM','STATUS',
  'CATATAN_ADMIN','DIPERIKSA_OLEH','WAKTU_DIPERIKSA','DISETUJUI_OLEH',
  'WAKTU_DISETUJUI','SUKET_DOC_ID','SUKET_PDF_ID','SUKET_PDF_URL','DIPERBARUI_PADA','TOKEN_AKSES_HASH',
  'FOTO_SELFIE_FILE_ID','FOTO_KEGIATAN_FILE_ID','KESIMPULAN','RENCANA_TINDAK_LANJUT','REWARD_TJ','JENIS_SURAT'
];
const TJ_QUICK_ACCESS_HEADERS = ['ID','NAMA_MENU','TUJUAN','IKON','URUTAN','AKTIF','JENIS'];
const TJ_AUDIT_HEADERS = ['WAKTU','ADMIN','TINDAKAN','OBJEK_ID','DETAIL'];

function ensureModuleSheet_(sheetName, headers) {
  const ss = getDatabase_();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);
  if (sheet.getLastRow() === 0 || !String(sheet.getRange(1, 1).getDisplayValue() || '').trim()) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    formatHeader_(sheet, headers.length);
  } else {
    // Add newly required columns only at the end. Existing data is never cleared or moved.
    const existingWidth = Math.max(sheet.getLastColumn(), headers.length);
    if (sheet.getMaxColumns() < existingWidth) sheet.insertColumnsAfter(sheet.getMaxColumns(), existingWidth - sheet.getMaxColumns());
    const firstRow = sheet.getRange(1, 1, 1, existingWidth).getDisplayValues()[0];
    headers.forEach(function(header) {
      if (firstRow.map(normalizeHeader_).indexOf(normalizeHeader_(header)) === -1) {
        const nextCol = sheet.getLastColumn() + 1;
        sheet.getRange(1, nextCol).setValue(header);
        firstRow.push(header);
      }
    });
    sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight('bold').setBackground('#dff5fb');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function normalizeHeader_(value) {
  return String(value || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]/g, '');
}

function getQuickAccessSheet_() {
  const sheet = ensureModuleSheet_(SHEET_QUICK_ACCESS, TJ_QUICK_ACCESS_HEADERS);
  if (sheet.getLastRow() < 2) {
    sheet.getRange(2, 1, 1, TJ_QUICK_ACCESS_HEADERS.length).setValues([[
      'QAC-TJ-001', 'PORTAL SUKET LENSA', 'presensi_suket', 'clipboard', 1, true, 'INTERNAL'
    ]]);
  }
  return sheet;
}
function getTjActivitiesSheet_() { return ensureModuleSheet_(SHEET_TJ_ACTIVITIES, TJ_ACTIVITY_HEADERS); }
function getTjAttendanceSheet_() { return ensureModuleSheet_(SHEET_TJ_ATTENDANCE, TJ_ATTENDANCE_HEADERS); }
function getTjAuditSheet_() { return ensureModuleSheet_(SHEET_TJ_AUDIT, TJ_AUDIT_HEADERS); }

function getQuickAccessMenus() {
  const sheet = getQuickAccessSheet_();
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, TJ_QUICK_ACCESS_HEADERS.length).getDisplayValues()
    .map(function(r) { return { id:r[0], title:r[1], target:r[2], icon:r[3] || 'link', order:Number(r[4] || 999), active:String(r[5]).toLowerCase() === 'true', type:(r[6] || 'URL').toUpperCase() }; })
    .filter(function(x) { return x.id && x.title && x.active; })
    .sort(function(a,b) { return a.order - b.order; });
}
function getAllQuickAccessMenus(password) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const sheet = getQuickAccessSheet_();
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, TJ_QUICK_ACCESS_HEADERS.length).getDisplayValues()
    .map(function(r) { return { id:r[0], title:r[1], target:r[2], icon:r[3] || 'link', order:Number(r[4] || 999), active:String(r[5]).toLowerCase() === 'true', type:(r[6] || 'URL').toUpperCase() }; })
    .filter(function(x) { return x.id; })
    .sort(function(a,b) { return a.order - b.order; });
}
function saveQuickAccessMenu(password, data) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  data = data || {};
  const title = String(data.title || '').trim();
  const type = String(data.type || 'URL').toUpperCase() === 'INTERNAL' ? 'INTERNAL' : 'URL';
  const target = type === 'INTERNAL' ? 'presensi_suket' : String(data.target || '').trim();
  if (!title) throw new Error('Nama Akses Cepat wajib diisi.');
  if (type === 'URL' && !/^https?:\/\/[^\s<>"']+$/i.test(target)) throw new Error('URL eksternal harus lengkap dengan http:// atau https://.');
  if (type === 'INTERNAL' && target !== 'presensi_suket') throw new Error('Tujuan internal belum didukung.');
  const sheet = getQuickAccessSheet_();
  const id = String(data.id || '') || ('QAC-' + Utilities.getUuid().slice(0, 8).toUpperCase());
  const row = [id, title, target, String(data.icon || 'link'), Math.max(1, Number(data.order || 999)), data.active !== false, type];
  const last = sheet.getLastRow();
  if (last >= 2) {
    const ids = sheet.getRange(2, 1, last - 1, 1).getDisplayValues().flat();
    const idx = ids.indexOf(id);
    if (idx >= 0) { sheet.getRange(idx + 2, 1, 1, row.length).setValues([row]); logTjAudit_('Kelola Akses Cepat', id, 'Menu akses cepat diubah'); return {success:true,message:'Akses Cepat berhasil diperbarui.'}; }
  }
  sheet.appendRow(row);
  logTjAudit_('Kelola Akses Cepat', id, 'Menu akses cepat ditambahkan');
  return {success:true,message:'Akses Cepat berhasil ditambahkan.'};
}
function deleteQuickAccessMenu(password, id) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const sheet = getQuickAccessSheet_();
  if (sheet.getLastRow() < 2) throw new Error('Belum ada Akses Cepat.');
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues().flat();
  const idx = ids.indexOf(String(id));
  if (idx < 0) throw new Error('Menu Akses Cepat tidak ditemukan.');
  if (String(ids[idx]) === 'QAC-TJ-001') {
    // Default internal module can be hidden via active=false, but never hard-deleted.
    const rowNum = idx + 2;
    sheet.getRange(rowNum, 6).setValue(false);
    logTjAudit_('Kelola Akses Cepat', id, 'Menu modul internal dinonaktifkan');
    return {success:true,message:'Modul internal dinonaktifkan, data dan pengaturan tetap tersimpan.'};
  }
  sheet.deleteRow(idx + 2);
  logTjAudit_('Kelola Akses Cepat', id, 'Menu akses cepat dihapus');
  return {success:true,message:'Akses Cepat berhasil dihapus.'};
}

function logTjAudit_(action, objectId, detail) {
  try {
    const sheet = getTjAuditSheet_();
    sheet.appendRow([new Date(), safeAdminName_(), String(action || ''), String(objectId || ''), String(detail || '')]);
  } catch (err) { console.error('Audit log gagal: ' + err.message); }
}
function safeAdminName_() {
  try { return Session.getActiveUser().getEmail() || 'Admin'; } catch (e) { return 'Admin'; }
}
function normalizeTjDate_(value) {
  const s = String(value || '').trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Tanggal wajib dipilih melalui kalender.');
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  if (d.getUTCFullYear() !== +m[1] || d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) throw new Error('Tanggal kegiatan tidak valid.');
  return s;
}
function normalizeTjTime_(value, required) {
  const s = String(value || '').trim();
  if (!s && !required) return '';
  if (!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(s)) throw new Error('Waktu harus dipilih dari pemilih waktu.');
  return s;
}
function dateToIsoTj_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, 'Asia/Jakarta', 'yyyy-MM-dd');
  const s = String(value || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : s;
}
function tjActivityRowToObject_(r) {
  return {
    id:String(r[0] || ''), title:String(r[1] || ''), date:dateToIsoTj_(r[2]), location:String(r[3] || ''),
    startTime:normalizeAgendaTime_(r[4]), endTime:normalizeAgendaTime_(r[5]), endTimeNotSet:r[6] === true || String(r[6]).toLowerCase() === 'true',
    organizer:String(r[7] || ''), personInCharge:String(r[8] || ''), description:String(r[9] || ''), internalNote:String(r[10] || ''),
    status:String(r[11] || 'Draf'), createdAt:r[12] instanceof Date ? r[12].toISOString() : String(r[12] || ''), updatedAt:r[13] instanceof Date ? r[13].toISOString() : String(r[13] || ''),
    proposerName:String(r[14] || ''), proposerKey:String(r[15] || '')
  };
}
function getPresensiActivitiesPublic() {
  const sheet = getTjActivitiesSheet_();
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, TJ_ACTIVITY_HEADERS.length).getValues().map(tjActivityRowToObject_)
    .filter(function(a) { return a.id && a.title && a.status === 'Aktif'; })
    .sort(function(a,b) { return (a.date + a.startTime).localeCompare(b.date + b.startTime); });
}
function getPresensiActivitiesAdmin(password) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const sheet = getTjActivitiesSheet_();
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, TJ_ACTIVITY_HEADERS.length).getValues().map(tjActivityRowToObject_)
    .filter(function(a) { return a.id; })
    .sort(function(a,b) { return (b.date + b.startTime).localeCompare(a.date + a.startTime); });
}
function getTjActivityById_(id) {
  const sheet = getTjActivitiesSheet_();
  if (sheet.getLastRow() < 2) return null;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, TJ_ACTIVITY_HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(id)) return { rowNumber:i + 2, item:tjActivityRowToObject_(rows[i]), row:rows[i] };
  return null;
}
function savePresensiActivity(password, data) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  data = data || {};
  const title = String(data.title || '').trim();
  if (!title) throw new Error('Judul kegiatan wajib diisi.');
  const date = normalizeTjDate_(data.date);
  const startTime = normalizeTjTime_(data.startTime, true);
  const endNotSet = data.endTimeNotSet === true || String(data.endTimeNotSet).toLowerCase() === 'true';
  const endTime = endNotSet ? '' : normalizeTjTime_(data.endTime, true);
  if (endTime && endTime < startTime) throw new Error('Waktu selesai tidak boleh lebih awal dari waktu mulai.');
  const status = String(data.status || 'Draf');
  const allowedStatus = ['Draf','Menunggu Persetujuan','Aktif','Ditutup','Diarsipkan'];
  if (allowedStatus.indexOf(status) < 0) throw new Error('Status kegiatan tidak valid.');
  const sheet = getTjActivitiesSheet_();
  const id = String(data.id || '') || ('TJ-' + Utilities.getUuid().slice(0, 10).toUpperCase());
  const existing = getTjActivityById_(id);
  const createdAt = existing ? existing.row[12] : new Date();
  const row = [id,title,new Date(date + 'T12:00:00'),String(data.location || '').trim(),startTime,endTime,endNotSet,
    String(data.organizer || '').trim(),String(data.personInCharge || '').trim(),String(data.description || '').trim(),String(data.internalNote || '').trim(),status,createdAt,new Date(),
    String(data.proposerName || (existing && existing.row[14]) || '').trim(),String(data.proposerKey || (existing && existing.row[15]) || '').trim()];
  if (existing) sheet.getRange(existing.rowNumber, 1, 1, TJ_ACTIVITY_HEADERS.length).setValues([row]); else sheet.appendRow(row);
  logTjAudit_(existing ? 'Edit kegiatan presensi' : 'Tambah kegiatan presensi', id, title + ' | Status: ' + status);
  return {success:true,message: existing ? 'Kegiatan berhasil diperbarui.' : 'Kegiatan berhasil ditambahkan.',id:id};
}

/** Pegawai dapat mengusulkan kegiatan. Kegiatan tidak muncul di daftar presensi sampai admin mengaktifkannya. */
function submitTjActivityProposal(data) {
  data = data || {};
  const employeeKey = String(data.employeeKey || '').trim();
  if (!employeeKey) throw new Error('Pilih nama pegawai pengusul.');
  const employee = getEmployeeDetails(employeeKey);
  const title = String(data.title || '').trim();
  const location = String(data.location || '').trim();
  const description = String(data.description || '').trim();
  const organizer = String(data.organizer || '').trim();
  const personInCharge = String(data.personInCharge || '').trim();
  if (!title || !location) throw new Error('Judul kegiatan dan lokasi wajib diisi.');
  if (title.length > 220 || location.length > 220) throw new Error('Judul atau lokasi terlalu panjang.');
  const date = normalizeTjDate_(data.date);
  const startTime = normalizeTjTime_(data.startTime, true);
  const endNotSet = data.endTimeNotSet === true || String(data.endTimeNotSet).toLowerCase() === 'true';
  const endTime = endNotSet ? '' : normalizeTjTime_(data.endTime, true);
  if (endTime && endTime < startTime) throw new Error('Waktu selesai tidak boleh lebih awal dari waktu mulai.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('Sistem sedang sibuk. Coba kembali sebentar lagi.');
  try {
    const sheet = getTjActivitiesSheet_();
    const id = 'TJ-' + Utilities.getUuid().slice(0, 10).toUpperCase();
    const now = new Date();
    const row = [id,title,new Date(date + 'T12:00:00'),location,startTime,endTime,endNotSet,
      organizer,personInCharge,description,'','Menunggu Persetujuan',now,now,employee.name,employee.key];
    sheet.appendRow(row);
    logTjAudit_('Usulan kegiatan oleh pegawai', id, employee.name + ' mengusulkan: ' + title);
    return {success:true,message:'Usulan kegiatan berhasil dikirim. Kegiatan akan muncul untuk presensi setelah diperiksa dan diaktifkan admin.',id:id,status:'Menunggu Persetujuan'};
  } finally { lock.releaseLock(); }
}
function trashTjFileSafely_(fileId) {
  const id = String(fileId || '').trim();
  if (!id) return;
  try { DriveApp.getFileById(id).setTrashed(true); }
  catch (err) { console.warn('File arsip tidak dapat dipindahkan ke sampah (' + id + '): ' + err.message); }
}

function trashTjAttendanceFiles_(row) {
  // Indeks kolom berdasarkan TJ_ATTENDANCE_HEADERS: tanda tangan, foto, dokumen SUKET, PDF.
  [row[12], row[13], row[21], row[22]].forEach(trashTjFileSafely_);
}

function deletePresensiActivity(password, activityId, reason) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const found = getTjActivityById_(activityId);
  if (!found) throw new Error('Kegiatan tidak ditemukan.');
  const attendanceSheet = getTjAttendanceSheet_();
  const last = attendanceSheet.getLastRow();
  const rows = last < 2 ? [] : attendanceSheet.getRange(2, 1, last - 1, TJ_ATTENDANCE_HEADERS.length).getValues();
  const related = [];
  rows.forEach(function(r, i) {
    if (String(r[1]) === String(activityId)) related.push({rowNumber:i + 2, row:r});
  });

  const why = String(reason || '').trim();
  if (!why) throw new Error('Alasan penghapusan wajib diisi.');
  // Catat audit sebelum penghapusan permanen agar tetap ada jejak administrasi.
  logTjAudit_('Hapus kegiatan beserta presensi', activityId,
    found.item.title + ' | Jumlah presensi dihapus: ' + related.length + ' | Alasan: ' + why +
    ' | SUKET terbit: ' + related.filter(function(x){return !!x.row[22];}).length);

  // Pindahkan foto, tanda tangan, dokumen sumber dan PDF terkait ke Trash.
  related.forEach(function(x) { trashTjAttendanceFiles_(x.row); });
  // Hapus baris presensi dari bawah ke atas agar nomor baris tidak bergeser.
  related.sort(function(a,b){ return b.rowNumber - a.rowNumber; }).forEach(function(x) {
    attendanceSheet.deleteRow(x.rowNumber);
  });
  getTjActivitiesSheet_().deleteRow(found.rowNumber);
  return {success:true,message:'Kegiatan dan ' + related.length + ' data presensi berhasil dihapus. File tanda tangan, dokumentasi, dan SUKET terkait dipindahkan ke Sampah Google Drive jika dapat diakses.'};
}

function deleteTjAttendance(password, attendanceId, reason) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const entry = getTjAttendanceById_(attendanceId);
  if (!entry) throw new Error('Data presensi tidak ditemukan.');
  const why = String(reason || '').trim();
  if (!why) throw new Error('Alasan penghapusan wajib diisi.');
  const sheet = getTjAttendanceSheet_();
  const row = entry.row.slice();
  // Audit mencatat metadata, tetapi tidak menyalin tanda tangan/foto ke log.
  logTjAudit_('Hapus permanen presensi', attendanceId,
    entry.item.name + ' | Kegiatan: ' + entry.item.activityTitle + ' | Status: ' + entry.item.status +
    ' | SUKET terbit: ' + (!!row[22]) + ' | Alasan: ' + why);
  trashTjAttendanceFiles_(row);
  sheet.deleteRow(entry.rowNumber);
  return {success:true,message:'Data presensi ' + entry.item.name + ' berhasil dihapus, termasuk tautan arsip SUKET. Berkas terkait dipindahkan ke Sampah Google Drive jika dapat diakses.'};
}

function getTjStatsAdmin(password) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const activities = getPresensiActivitiesAdmin(password);
  const attendanceSheet = getTjAttendanceSheet_();
  const rows = attendanceSheet.getLastRow() < 2 ? [] : attendanceSheet.getRange(2, 1, attendanceSheet.getLastRow()-1, TJ_ATTENDANCE_HEADERS.length).getValues();
  return {
    activities:activities.length,
    pendingActivityProposals:activities.filter(function(a){ return a.status === 'Menunggu Persetujuan'; }).length,
    activeActivities:activities.filter(function(a){ return a.status === 'Aktif'; }).length,
    attendance:rows.length,
    waiting:rows.filter(function(r){ return ['Menunggu pemeriksaan','Perlu koreksi'].indexOf(String(r[15])) >= 0; }).length,
    approved:rows.filter(function(r){ return ['Disetujui','PDF terbit'].indexOf(String(r[15])) >= 0; }).length
  };
}

// ----- Master pegawai: pembacaan fleksibel berdasarkan header spreadsheet -----
function employeeHeaderAliases_() {
  return {
    name:['nama','namapegawai','namalengkap','pegawai','namaasn','namapegawaiasn','namatenaga','namapegawai'],
    nip:['nip','nippegawai','nomorindukpegawai','nipbaru','niplama'],
    agency:['instansi','unitkerja','namaunit','unit','upt','puskesmas'],
    gender:['jeniskelamin','jk','gender'],
    email:['email','poselektronik','poselemail','alamatemail'],
    phone:['nomorhp','nohp','handphone','hp','telepon','nomortelepon','nomorwa'],
    position:['jabatan','namajabatan','jabatanpegawai','jabatanfungsional'],
    rank:['pangkatgolongan','pangkat','golongan','pangkatdan golongan','pangkatgol','pangkatgolruang']
  };
}
function findEmployeeMasterTables_() {
  if (!PropertiesService.getScriptProperties().getProperty(MASTER_EMPLOYEE_SPREADSHEET_ID_PROP)) throw new Error('ID master pegawai belum dikonfigurasi.');
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(MASTER_EMPLOYEE_SPREADSHEET_ID_PROP));
  const requestedSheet = PropertiesService.getScriptProperties().getProperty('MASTER_EMPLOYEE_SHEET_NAME');
  const sheets = requestedSheet ? [ss.getSheetByName(requestedSheet)].filter(Boolean) : ss.getSheets();
  const aliases = employeeHeaderAliases_();
  const candidates = [];
  for (let s = 0; s < sheets.length; s++) {
    const sh = sheets[s];
    if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 1) continue;
    const scan = sh.getRange(1,1,Math.min(12, sh.getLastRow()),sh.getLastColumn()).getDisplayValues();
    for (let h = 0; h < scan.length; h++) {
      const normalized = scan[h].map(normalizeHeader_);
      const indexes = {};
      Object.keys(aliases).forEach(function(key) {
        indexes[key] = normalized.findIndex(function(head) { return aliases[key].some(function(alias){ return normalizeHeader_(alias) === head; }); });
      });
      if (indexes.name >= 0) {
        candidates.push({spreadsheet:ss,sheet:sh,headerRow:h+1,indexes:indexes});
        break;
      }
    }
  }
  if (!candidates.length) throw new Error('Kolom Nama pegawai tidak ditemukan pada sheet mana pun di master pegawai. Pastikan ada header Nama/Nama Pegawai.');
  return candidates;
}
function findEmployeeMaster_() {
  return findEmployeeMasterTables_()[0];
}
function employeeFromMasterRow_(master, rowNumber, values) {
  function value(key) { const i = master.indexes[key]; return i >= 0 ? String(values[i] || '').trim() : ''; }
  const name = value('name');
  if (!name) return null;
  const nip = value('nip');
  const keySeed = String(rowNumber) + '|' + name.toLowerCase() + '|' + nip + '|' + master.sheet.getName();
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, keySeed, Utilities.Charset.UTF_8);
  const suffix = Utilities.base64EncodeWebSafe(digest).replace(/[^A-Za-z0-9]/g,'').slice(0,10);
  return {key:'EMP-' + rowNumber + '-' + suffix, name:name, nip:nip, agency:value('agency') || 'UPT Puskesmas Lendah I', gender:value('gender'), email:value('email'), phone:value('phone'), position:value('position'), rank:value('rank'), sourceSheet:master.sheet.getName()};
}
function getMasterEmployees_() {
  const tables = findEmployeeMasterTables_();
  const byName = {};
  tables.forEach(function(master, tableIndex) {
    const last = master.sheet.getLastRow();
    if (last <= master.headerRow) return;
    const rows = master.sheet.getRange(master.headerRow + 1,1,last-master.headerRow,master.sheet.getLastColumn()).getDisplayValues();
    rows.forEach(function(values,i) {
      const employee = employeeFromMasterRow_(master,master.headerRow+1+i,values);
      if (!employee) return;
      const normalizedName = normalizeHeader_(employee.name);
      if (!normalizedName) return;
      if (!byName[normalizedName]) {
        byName[normalizedName] = employee;
      } else {
        const existing = byName[normalizedName];
        ['nip','agency','gender','email','phone','position','rank'].forEach(function(field) {
          if (!existing[field] && employee[field]) existing[field] = employee[field];
        });
      }
    });
  });
  return Object.keys(byName).map(function(k){return byName[k];}).sort(function(a,b){return a.name.localeCompare(b.name,'id');});
}
function inspectEmployeeMasterSheets() {
  const tables = findEmployeeMasterTables_();
  const report = tables.map(function(t){
    return {sheetName:t.sheet.getName(),headerRow:t.headerRow,columns:t.sheet.getRange(t.headerRow,1,1,t.sheet.getLastColumn()).getDisplayValues()[0],detectedFields:Object.keys(t.indexes).filter(function(k){return t.indexes[k]>=0;})};
  });
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}
function getEmployeeOptions() {
  return getMasterEmployees_().map(function(e){ return {key:e.key, name:e.name}; }).sort(function(a,b){ return a.name.localeCompare(b.name,'id'); });
}
function getEmployeeDetails(employeeKey) {
  const employees = getMasterEmployees_();
  const employee = employees.find(function(e){ return e.key === String(employeeKey || ''); });
  if (!employee) throw new Error('Pegawai tidak ditemukan atau master pegawai berubah. Muat ulang daftar pegawai.');
  // Only send one selected employee's fields, never a roster containing all personal information.
  return employee;
}

function getTjDriveFolder_(propertyName, folderName, parentId) {
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty(propertyName);
  if (existingId) {
    try { return DriveApp.getFolderById(existingId); } catch (e) { props.deleteProperty(propertyName); }
  }
  let folder;
  if (parentId) folder = DriveApp.getFolderById(parentId).createFolder(folderName);
  else folder = DriveApp.createFolder(folderName);
  props.setProperty(propertyName, folder.getId());
  return folder;
}
function getTjFolders_() {
  const root = getTjDriveFolder_(TJ_ROOT_FOLDER_PROP, 'JADWAL_LENSA - Arsip Presensi dan SUKET TJ', '');
  const photos = getTjDriveFolder_(TJ_PHOTO_FOLDER_PROP, 'Dokumentasi Presensi', root.getId());
  const signatures = getTjDriveFolder_(TJ_SIGNATURE_FOLDER_PROP, 'Tanda Tangan Presensi', root.getId());
  const docs = getTjDriveFolder_(TJ_DOC_FOLDER_PROP, 'Dokumen SUKET - sumber', root.getId());
  const pdfs = getTjDriveFolder_(TJ_PDF_FOLDER_PROP, 'SUKET PDF Final', root.getId());
  return {root:root, photos:photos, signatures:signatures, docs:docs, pdfs:pdfs};
}
function saveImageDataUrl_(dataUrl, folder, baseName, required) {
  const raw = String(dataUrl || '').trim();
  if (!raw) { if (required) throw new Error('Tanda tangan wajib dibuat sebelum mengirim presensi.'); return ''; }
  const match = raw.match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=\r\n]+)$/i);
  if (!match || TJ_ALLOWED_IMAGE_TYPES.indexOf(match[1].toLowerCase()) < 0) throw new Error('Format gambar tidak didukung. Gunakan JPEG, PNG, atau WEBP.');
  const bytes = Utilities.base64Decode(match[2].replace(/\s/g,''));
  if (bytes.length > TJ_MAX_IMAGE_BYTES) throw new Error('Ukuran gambar terlalu besar. Maksimal 5 MB sebelum kompresi.');
  const ext = match[1].toLowerCase().split('/')[1].replace('jpeg','jpg');
  const blob = Utilities.newBlob(bytes, match[1].toLowerCase(), baseName + '.' + ext);
  const file = folder.createFile(blob);
  file.setDescription('Arsip terbatas Portal PORTAL SUKET LENSA. Jangan ubah akses file menjadi publik.');
  return file.getId();
}
function submitPresensiTj(data) {
  data = data || {};
  const activityId = String(data.activityId || '').trim();
  if (!activityId) throw new Error('Kegiatan belum dipilih.');
  const foundActivity = getTjActivityById_(activityId);
  if (!foundActivity || foundActivity.item.status !== 'Aktif') throw new Error('Presensi kegiatan ini sudah ditutup atau tidak aktif.');
  const employeeKey = String(data.employeeKey || '').trim();
  const employee = getEmployeeDetails(employeeKey);
  const email = String(data.email || '').trim();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Format email tidak valid.');
  if (!(data.consent === true || String(data.consent).toLowerCase() === 'true')) throw new Error('Persetujuan penggunaan data wajib dicentang.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Sistem sedang memproses presensi lain. Silakan coba beberapa saat lagi.');
  let signatureFileId = '', photoFileId = '';
  try {
    const sheet = getTjAttendanceSheet_();
    if (sheet.getLastRow() >= 2) {
      const rows = sheet.getRange(2,1,sheet.getLastRow()-1,TJ_ATTENDANCE_HEADERS.length).getValues();
      const duplicate = rows.some(function(r){ return String(r[1]) === activityId && String(r[3]) === employeeKey && String(r[15]) !== 'Dibatalkan'; });
      if (duplicate) throw new Error('Presensi untuk pegawai dan kegiatan ini sudah tercatat. Hubungi admin apabila perlu koreksi.');
    }
    const signature = String(data.signatureData || '');
    if (!signature) throw new Error('Tanda tangan wajib dibuat sebelum mengirim presensi.');
    const folders = getTjFolders_();
    const stamp = Utilities.formatDate(new Date(),'Asia/Jakarta','yyyyMMdd_HHmmss');
    signatureFileId = saveImageDataUrl_(signature, folders.signatures, 'TTD_' + stamp + '_' + employee.name.replace(/[^A-Za-z0-9_-]/g,'_'), true);
    if (String(data.photoData || '').trim()) photoFileId = saveImageDataUrl_(data.photoData, folders.photos, 'DOK_' + stamp + '_' + employee.name.replace(/[^A-Za-z0-9_-]/g,'_'), false);
    const id = 'TJP-' + Utilities.getUuid().slice(0, 12).toUpperCase();
    const accessToken = Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase();
    const accessTokenHash = hashTjAccessToken_(accessToken);
    sheet.appendRow([
      id, activityId, foundActivity.item.title, employee.key, employee.name, employee.nip, employee.agency,
      employee.gender, email || employee.email, employee.phone, employee.position, employee.rank,
      signatureFileId, photoFileId, new Date(), 'Menunggu pemeriksaan', '', '', '', '', '', '', '', '', new Date(), accessTokenHash
    ]);
    logTjAudit_('Kirim presensi', id, employee.name + ' | ' + foundActivity.item.title);
    return {success:true, message:'Presensi berhasil dikirim. Simpan ID bukti dan kode privat untuk memeriksa status atau mengunduh SUKET.', attendanceId:id, accessToken:accessToken, submittedAt:new Date().toISOString()};
  } catch (err) {
    // Best-effort cleanup prevents orphaned uploads on a failed transaction.
    [signatureFileId, photoFileId].filter(Boolean).forEach(function(fileId){ try { DriveApp.getFileById(fileId).setTrashed(true); } catch (cleanupError) {} });
    throw err;
  } finally { lock.releaseLock(); }
}

/** Alur ringkas: satu formulir membuat catatan kegiatan dan presensi sekaligus. */
function submitCombinedTjSuket(data) {
  data = data || {};
  const employeeKey = String(data.employeeKey || '').trim();
  if (!employeeKey) throw new Error('Nama pegawai wajib diisi.');
  const employee = getEmployeeDetails(employeeKey);
  const title = String(data.title || '').trim();
  const location = String(data.location || '').trim();
  const description = String(data.description || '').trim();
  const organizer = String(data.organizer || '').trim();
  const personInCharge = String(data.personInCharge || '').trim();
  const conclusion = String(data.conclusion || '').trim();
  const followUp = String(data.followUp || '').trim();
  const jenisSurat = String(data.jenisSurat || 'KEDINASAN').toUpperCase();
  if (!['KEDINASAN','NON_KEDINASAN'].includes(jenisSurat)) throw new Error('Jenis surat tidak dikenali.');
  const rewardTJ = jenisSurat === 'NON_KEDINASAN' ? false : (data.rewardTJ === true || String(data.rewardTJ).toLowerCase() === 'true');
  if (!title || !location) throw new Error('Nama/judul kegiatan dan lokasi wajib diisi.');
  if (!conclusion) throw new Error('Kesimpulan wajib diisi.');
  if (!followUp) throw new Error('Rencana tindak lanjut wajib diisi.');
  if (conclusion.length > 200 || followUp.length > 200) throw new Error('Kesimpulan dan rencana tindak lanjut maksimal 200 karakter masing-masing.');
  const date = normalizeTjDate_(data.date);
  const startTime = normalizeTjTime_(data.startTime, true);
  const endNotSet = data.endTimeNotSet === true || String(data.endTimeNotSet).toLowerCase() === 'true';
  const endTime = endNotSet ? '' : normalizeTjTime_(data.endTime, true);
  if (endTime && endTime < startTime) throw new Error('Waktu selesai tidak boleh lebih awal dari waktu mulai.');
  if (!(data.consent === true || String(data.consent).toLowerCase() === 'true')) throw new Error('Persetujuan penggunaan data wajib dicentang.');
  const signature = String(data.signatureData || '');
  if (!signature) throw new Error('Tanda tangan digital wajib dibuat.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Sistem sedang sibuk. Coba kembali beberapa saat lagi.');
  let signatureFileId = '', selfieFileId = '', activityPhotoFileId = '';
  try {
    const activities = getTjActivitiesSheet_();
    const attendance = getTjAttendanceSheet_();
    const activityId = 'TJ-' + Utilities.getUuid().slice(0,10).toUpperCase();
    const attendanceId = 'TJP-' + Utilities.getUuid().replace(/-/g,'').slice(0,16).toUpperCase();
    const now = new Date();
    activities.appendRow([activityId,title,new Date(date+'T12:00:00'),location,startTime,endTime,endNotSet,organizer,personInCharge,description,'','Ditutup',now,now,employee.name,employee.key]);
    const folders = getTjFolders_();
    const stamp = Utilities.formatDate(now,'Asia/Jakarta','yyyyMMdd_HHmmss');
    const safeName = employee.name.replace(/[^A-Za-z0-9_-]/g,'_');
    signatureFileId = saveImageDataUrl_(signature,folders.signatures,'TTD_'+stamp+'_'+safeName,true);
    if (String(data.selfieData || '').trim()) selfieFileId = saveImageDataUrl_(data.selfieData,folders.photos,'SELFIE_TIMESTAMP_'+stamp+'_'+safeName,false);
    if (String(data.activityPhotoData || '').trim()) activityPhotoFileId = saveImageDataUrl_(data.activityPhotoData,folders.photos,'FOTO_KEGIATAN_'+stamp+'_'+safeName,false);
    const row = [attendanceId,activityId,title,employee.key,employee.name,employee.nip,employee.agency,employee.gender,'',employee.phone,employee.position,employee.rank,signatureFileId,activityPhotoFileId,now,'Menunggu pemeriksaan','','','','','','','','',now,'',selfieFileId,activityPhotoFileId,conclusion,followUp,rewardTJ?'YA':'TIDAK',jenisSurat];
    // Pastikan kolom reward tersedia pada sheet lama tanpa mengubah kolom terdahulu.
    if (attendance.getLastColumn() < TJ_ATTENDANCE_HEADERS.length) attendance.getRange(1,TJ_ATTENDANCE_HEADERS.length).setValue('REWARD_TJ');
    attendance.appendRow(row);
    if (rewardTJ) {
      const tjSheet = getRekapTJSheet_();
      const tjId = 'TJ-SUKET-' + attendanceId;
      const tjCategory = employee.category === 'PPPK Paruh waktu' ? 'PPPK_PARUH_WAKTU' : employee.category;
      const existingTjIds = tjSheet.getLastRow()>1 ? tjSheet.getRange(2,1,tjSheet.getLastRow()-1,1).getDisplayValues().flat() : [];
      if (existingTjIds.indexOf(tjId) < 0) tjSheet.appendRow([tjId,tjCategory,employee.key,employee.name,new Date(date+'T12:00:00'),title,'Otomatis dari pengajuan SUKET '+attendanceId,'Belum diambil','',now,now]);
    }
    logTjAudit_('Pengajuan SUKET dan presensi',attendanceId,employee.name+' | '+title+' | Menunggu pemeriksaan');
    return {success:true,message:'Pengajuan SUKET dan presensi berhasil dikirim. Pantau statusnya pada Daftar Pengajuan.',attendanceId:attendanceId,activityId:activityId};
  } catch (err) {
    [signatureFileId,selfieFileId,activityPhotoFileId].filter(Boolean).forEach(function(id){try{DriveApp.getFileById(id).setTrashed(true);}catch(e){}});
    throw err;
  } finally { lock.releaseLock(); }
}

/** Daftar status sederhana tanpa kode privat; PDF hanya dapat diminta untuk ID pengajuan yang telah disetujui/terbit. */
function getPublicTjSubmissionList() {
  const sheet=getTjAttendanceSheet_();let rows=[];
  if(sheet.getLastRow()>=2)rows=sheet.getRange(2,1,sheet.getLastRow()-1,TJ_ATTENDANCE_HEADERS.length).getValues().map(function(r){return {id:String(r[0]||''),name:String(r[4]||''),title:String(r[2]||''),submittedAt:r[14] instanceof Date?Utilities.formatDate(r[14],'Asia/Jakarta','dd MMM yyyy HH:mm')+' WIB':String(r[14]||''),status:String(r[15]||'Menunggu pemeriksaan'),note:String(r[16]||''),pdfReady:String(r[15]||'')==='PDF terbit'&&!!r[22],pdfUrl:String(r[23]||''),jenisSurat:String(r[31]||'KEDINASAN'),source:'PRESENSI'};});
  const standalone=getStandaloneSuketSheetV2_();if(standalone.getLastRow()>=2)rows=rows.concat(standalone.getRange(2,1,standalone.getLastRow()-1,26).getValues().map(function(r){return {id:String(r[0]||''),name:String(r[3]||''),title:(String(r[1])==='TURUN_JAGA'?'SUKET TURUN JAGA':'SUKET GANGGUAN SISTEM')+' — '+String(r[8]||r[12]||''),submittedAt:r[20] instanceof Date?Utilities.formatDate(r[20],'Asia/Jakarta','dd MMM yyyy HH:mm')+' WIB':String(r[20]||''),status:String(r[16]||''),note:String(r[25]||''),pdfReady:String(r[16])==='PDF terbit'&&!!r[19],pdfUrl:String(r[19]||''),source:'MANDIRI'};}));
  return rows.sort(function(a,b){return String(b.submittedAt).localeCompare(String(a.submittedAt));});
}

function getPublicTjSuketPdfData(attendanceId) {
  const id = String(attendanceId||'').trim().toUpperCase();
  if (!/^TJP-[A-Z0-9]{16}$/.test(id)) throw new Error('ID pengajuan tidak valid.');
  const entry = getTjAttendanceById_(id);
  if (!entry || entry.item.status !== 'PDF terbit' || !entry.item.suketPdfId) throw new Error('SUKET belum disetujui atau belum diterbitkan.');
  const file = DriveApp.getFileById(entry.item.suketPdfId);
  return {name:file.getName(),mimeType:'application/pdf',base64:Utilities.base64Encode(file.getBlob().getBytes())};
}

function hashTjAccessToken_(token) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token || '').trim().toUpperCase(), Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(digest).replace(/=+$/g, '');
}

/** Public lookup reveals only status and a PDF link for the matching private token. */
function checkMyTjSubmission(attendanceId, accessToken) {
  const id = String(attendanceId || '').trim().toUpperCase();
  const token = String(accessToken || '').trim().toUpperCase();
  if (!id || !token) throw new Error('ID bukti dan kode privat wajib diisi.');
  if (!/^[A-Z0-9-]{8,40}$/.test(id) || !/^[A-Z0-9]{12,24}$/.test(token)) throw new Error('ID bukti atau kode privat tidak sesuai format.');
  const sheet = getTjAttendanceSheet_();
  if (sheet.getLastRow() < 2) throw new Error('Data presensi tidak ditemukan.');
  const values = sheet.getRange(2, 1, sheet.getLastRow()-1, TJ_ATTENDANCE_HEADERS.length).getValues();
  const expectedHash = hashTjAccessToken_(token);
  for (let i=0; i<values.length; i++) {
    const row = values[i];
    if (String(row[0] || '').toUpperCase() !== id) continue;
    const storedHash = String(row[25] || '');
    if (!storedHash || storedHash !== expectedHash) throw new Error('ID bukti atau kode privat salah.');
    const status = String(row[15] || 'Menunggu pemeriksaan');
    const statusText = status === 'PDF terbit' ? 'SUKET sudah diterbitkan.' :
      status === 'Disetujui' ? 'Presensi disetujui. SUKET menunggu penerbitan admin.' :
      status === 'Perlu koreksi' ? 'Presensi perlu koreksi. Hubungi admin sesuai catatan yang diberikan.' :
      status === 'Terverifikasi' ? 'Presensi terverifikasi dan menunggu persetujuan akhir.' :
      status === 'Dibatalkan' ? 'Presensi dibatalkan. Hubungi admin jika ada kekeliruan.' : 'Presensi sedang menunggu pemeriksaan admin.';
    return {success:true, attendanceId:id, name:String(row[4] || ''), activityTitle:String(row[2] || ''), status:status, statusText:statusText, submittedAt:row[14] instanceof Date ? Utilities.formatDate(row[14], 'Asia/Jakarta', 'dd MMM yyyy HH:mm') + ' WIB' : String(row[14] || ''), pdfReady:status === 'PDF terbit' && Boolean(row[22])};
  }
  throw new Error('ID bukti atau kode privat salah.');
}

function getMyTjSuketPdfData(attendanceId, accessToken) {
  const verified = checkMyTjSubmission(attendanceId, accessToken);
  if (!verified.pdfReady) throw new Error('SUKET belum diterbitkan admin. Cek kembali statusnya nanti.');
  const entry = getTjAttendanceById_(attendanceId);
  if (!entry || entry.item.status !== 'PDF terbit' || !entry.item.suketPdfId) throw new Error('File SUKET belum tersedia.');
  const file = DriveApp.getFileById(entry.item.suketPdfId);
  const blob = file.getBlob();
  return {name:file.getName(), mimeType:'application/pdf', base64:Utilities.base64Encode(blob.getBytes())};
}

function attendanceRowToAdminObject_(r) {
  function driveUrl(id) { return id ? 'https://drive.google.com/open?id=' + encodeURIComponent(String(id)) : ''; }
  return {
    id:String(r[0] || ''), activityId:String(r[1] || ''), activityTitle:String(r[2] || ''), jenisSurat:String(r[31] || 'KEDINASAN'), employeeKey:String(r[3] || ''),
    name:String(r[4] || ''), nip:String(r[5] || ''), agency:String(r[6] || ''), gender:String(r[7] || ''), email:String(r[8] || ''),
    phone:String(r[9] || ''), position:String(r[10] || ''), rank:String(r[11] || ''), signatureFileId:String(r[12] || ''), photoFileId:String(r[13] || ''),
    signatureUrl:driveUrl(r[12]), photoUrl:driveUrl(r[13]), submittedAt:r[14] instanceof Date ? r[14].toISOString() : String(r[14] || ''),
    status:String(r[15] || 'Menunggu pemeriksaan'), adminNote:String(r[16] || ''), checkedBy:String(r[17] || ''), checkedAt:r[18] instanceof Date ? r[18].toISOString() : String(r[18] || ''),
    approvedBy:String(r[19] || ''), approvedAt:r[20] instanceof Date ? r[20].toISOString() : String(r[20] || ''), suketDocId:String(r[21] || ''), suketPdfId:String(r[22] || ''), suketPdfUrl:String(r[23] || ''), updatedAt:r[24] instanceof Date ? r[24].toISOString() : String(r[24] || ''),
    selfieFileId:String(r[26] || ''), activityPhotoFileId:String(r[27] || ''), conclusion:String(r[28] || ''), followUp:String(r[29] || ''), jenisSurat:String(r[31] || 'KEDINASAN')
  };
}
function getTjAttendanceAdmin(password, activityId) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const sheet = getTjAttendanceSheet_();
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2,1,sheet.getLastRow()-1,TJ_ATTENDANCE_HEADERS.length).getValues().map(attendanceRowToAdminObject_)
    .filter(function(a){ return !activityId || a.activityId === String(activityId); })
    .sort(function(a,b){ return String(b.submittedAt).localeCompare(String(a.submittedAt)); });
}
function getTjAttendanceById_(id) {
  const sheet = getTjAttendanceSheet_();
  if (sheet.getLastRow() < 2) return null;
  const rows = sheet.getRange(2,1,sheet.getLastRow()-1,TJ_ATTENDANCE_HEADERS.length).getValues();
  for (let i=0; i<rows.length; i++) if (String(rows[i][0]) === String(id)) return {rowNumber:i+2,row:rows[i],item:attendanceRowToAdminObject_(rows[i])};
  return null;
}
function updateTjAttendanceStatus(password, attendanceId, newStatus, note) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const allowed = ['Menunggu pemeriksaan','Perlu koreksi','Terverifikasi','Disetujui'];
  const status = String(newStatus || '');
  if (allowed.indexOf(status) < 0) throw new Error('Status presensi tidak diperbolehkan.');
  const entry = getTjAttendanceById_(attendanceId);
  if (!entry) throw new Error('Data presensi tidak ditemukan.');
  if (entry.item.status === 'PDF terbit' && status !== 'Disetujui') throw new Error('SUKET sudah terbit. Perubahan status memerlukan prosedur pemeriksaan ulang.');
  const sheet = getTjAttendanceSheet_();
  const row = entry.row.slice();
  row[15] = status; row[16] = String(note || '').trim(); row[17] = safeAdminName_(); row[18] = new Date();
  if (status === 'Disetujui') { row[19] = safeAdminName_(); row[20] = new Date(); }
  row[24] = new Date();
  sheet.getRange(entry.rowNumber,1,1,TJ_ATTENDANCE_HEADERS.length).setValues([row]);
  logTjAudit_('Ubah status presensi', attendanceId, status + ' | ' + row[16]);
  return {success:true,message:'Status presensi diperbarui menjadi ' + status + '.'};
}

function getNonKedinasanSuketTemplateFile_() {
  const id = String(PropertiesService.getScriptProperties().getProperty('SUKET_NON_KEDINASAN_TEMPLATE_ID') || '').trim();
  if (!id) throw new Error('Template SUKET Non Kedinasan belum diatur. Tambahkan Script Property SUKET_NON_KEDINASAN_TEMPLATE_ID berisi ID Google Dokumen template.');
  let file;
  try { file = DriveApp.getFileById(id); } catch (e) { throw new Error('Template SUKET Non Kedinasan tidak dapat dibuka. Periksa ID pada Script Property SUKET_NON_KEDINASAN_TEMPLATE_ID.'); }
  if (file.getMimeType() !== MimeType.GOOGLE_DOCS && file.getMimeType() !== 'application/vnd.google-apps.document') throw new Error('Template SUKET Non Kedinasan harus berupa Google Dokumen.');
  return file;
}

function getNativeSuketTemplateFile_() {
  const props = PropertiesService.getScriptProperties();
  const configuredId = String(props.getProperty(TJ_NATIVE_TEMPLATE_PROP) || '').trim();
  const templateId = configuredId || props.getProperty(SUKET_TEMPLATE_FILE_ID_PROP);
  if (!templateId) throw new Error('ID template SUKET belum diatur. Isi Script Properties SUKET_NATIVE_TEMPLATE_ID dengan ID Google Dokumen template.');

  let sourceFile;
  try {
    sourceFile = DriveApp.getFileById(templateId);
  } catch (e) {
    throw new Error('ID template SUKET tidak dapat dibuka: ' + templateId + '. Periksa Script Properties SUKET_NATIVE_TEMPLATE_ID; isi hanya ID dokumen, bukan URL lengkap atau teks tambahan.');
  }

  const GOOGLE_DOCS_MIME = 'application/vnd.google-apps.document';
  if (sourceFile.getMimeType() === MimeType.GOOGLE_DOCS || sourceFile.getMimeType() === GOOGLE_DOCS_MIME) return sourceFile;

  // Convert only a copy. Support Advanced Drive Service v2 (insert) and v3 (create).
  // v2's method is insert(resource, mediaData, optionalArgs); v3's method is create(resource, mediaData, optionalArgs).
  let conversionErrorText = '';
  try {
    if (typeof Drive !== 'undefined' && Drive.Files) {
      let converted = null;
      if (typeof Drive.Files.insert === 'function') {
        converted = Drive.Files.insert(
          { title: 'SALINAN GOOGLE DOCS - Template SUKET TJ', mimeType: GOOGLE_DOCS_MIME },
          sourceFile.getBlob(),
          { convert: true }
        );
      } else if (typeof Drive.Files.create === 'function') {
        converted = Drive.Files.create(
          { name: 'SALINAN GOOGLE DOCS - Template SUKET TJ', mimeType: GOOGLE_DOCS_MIME },
          sourceFile.getBlob(),
          { fields: 'id,name,mimeType' }
        );
      }
      if (converted && converted.id) {
        const convertedFile = DriveApp.getFileById(converted.id);
        if (convertedFile.getMimeType() === GOOGLE_DOCS_MIME || convertedFile.getMimeType() === MimeType.GOOGLE_DOCS) {
          props.setProperty(TJ_NATIVE_TEMPLATE_PROP, converted.id);
          return convertedFile;
        }
        conversionErrorText = 'Google Drive tidak menghasilkan file Google Dokumen dari salinan template.';
      } else {
        conversionErrorText = 'Layanan Drive API tidak mengembalikan ID dokumen hasil konversi.';
      }
    } else {
      conversionErrorText = 'Advanced Google Drive service belum diaktifkan.';
    }
  } catch (conversionError) {
    conversionErrorText = conversionError && conversionError.message ? conversionError.message : String(conversionError);
    console.error('Konversi salinan template gagal: ' + conversionErrorText);
  }

  throw new Error('Template yang dipilih bukan Google Dokumen (terdeteksi: ' + sourceFile.getMimeType() + '). ID yang dipakai: ' + templateId + '. Periksa Project Settings > Script Properties: SUKET_NATIVE_TEMPLATE_ID harus berisi ID Google Dokumen hasil konversi, bukan ID Word/PDF dan bukan URL lengkap. Jika ID sudah benar, buka Advanced Google Services dan aktifkan Google Drive API. Detail konversi: ' + conversionErrorText);
}
function replaceTemplateText_(container, searchText, replacement) {
  if (!container) return;
  const pattern = String(searchText).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  container.replaceText(pattern, String(replacement == null ? '' : replacement));
}
function findSuketActivityTable_(body) {
  const tables = body.getTables();
  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    for (let r = 0; r < Math.min(table.getNumRows(), 3); r++) {
      const row = table.getRow(r);
      const cells = [];
      for (let c = 0; c < row.getNumCells(); c++) cells.push(String(row.getCell(c).getText() || '').toLowerCase().replace(/\s+/g, ' ').trim());
      const joined = cells.join(' | ');
      if (joined.indexOf('hari/tanggal') !== -1 && (joined.indexOf('kegiatan') !== -1 || joined.indexOf('keperluan') !== -1) && joined.indexOf('lokasi') !== -1 && joined.indexOf('dokumentasi') !== -1) {
        return {table:table, headerRow:r, dataRow:r + 1};
      }
    }
  }
  return null;
}

function insertOnePhotoIntoCell_(cell, fileId, width, height) {
  if (!fileId || !cell) return false;
  let p = null;
  for (let i = 0; i < cell.getNumChildren(); i++) {
    const child = cell.getChild(i);
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      p = child.asParagraph();
      if (/dokumentasi/i.test(p.getText())) p.editAsText().setText('');
      break;
    }
  }
  if (!p) p = cell.appendParagraph('');
  // Gunakan lebar hampir penuh kolom dokumentasi dan pertahankan rasio asli.
  p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  p.setSpacingBefore(1); p.setSpacingAfter(1); p.setLineSpacing(1.0);
  const img = p.appendInlineImage(DriveApp.getFileById(fileId).getBlob());
  const ow = Number(img.getWidth()) || width, oh = Number(img.getHeight()) || height;
  const scale = Math.min(width / ow, height / oh); // boleh upscale agar mengisi area kolom
  img.setWidth(Math.max(1, Math.round(ow * scale)));
  img.setHeight(Math.max(1, Math.round(oh * scale)));
  return true;
}

function insertDocumentationPhotosInTemplate_(body, selfieId, activityPhotoId) {
  const found = findSuketActivityTable_(body);
  if (!found) return false;
  const table = found.table;
  let selfieCell = null, activityCell = null, fallbackCell = null;
  for (let r = found.dataRow; r < table.getNumRows(); r++) {
    const row = table.getRow(r);
    for (let c = 0; c < row.getNumCells(); c++) {
      const cell = row.getCell(c), txt = String(cell.getText() || '').toLowerCase();
      if (txt.indexOf('dokumentasi 1') !== -1 || txt.indexOf('swafoto') !== -1 || txt.indexOf('selfie') !== -1) selfieCell = cell;
      if (txt.indexOf('dokumentasi 2') !== -1 || txt.indexOf('foto kegiatan') !== -1) activityCell = cell;
      if (c === row.getNumCells()-1) fallbackCell = cell;
    }
  }
  if (!selfieCell) selfieCell = fallbackCell;
  if (!activityCell && selfieCell !== fallbackCell) activityCell = fallbackCell;
  let ok = true;
  if (selfieId) ok = insertOnePhotoIntoCell_(selfieCell, selfieId, 252, 188) && ok;
  if (activityPhotoId) {
    const target = activityCell || selfieCell;
    ok = insertOnePhotoIntoCell_(target, activityPhotoId, 252, 188) && ok;
  }
  return ok;
}


function setSuketTableCellText_(cell, value, fontSize) {
  if (!cell) return false;
  const txt = String(value || '').trim();
  let firstParagraph = null;
  for (let i = 0; i < cell.getNumChildren(); i++) {
    const child = cell.getChild(i);
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      if (!firstParagraph) firstParagraph = child.asParagraph();
      else child.removeFromParent();
    }
  }
  if (!firstParagraph) firstParagraph = cell.appendParagraph('');
  firstParagraph.editAsText().setText(txt).setFontFamily('Arial').setFontSize(fontSize || 9.5).setBold(false);
  firstParagraph.setSpacingBefore(2); firstParagraph.setSpacingAfter(2); firstParagraph.setLineSpacing(1.0);
  return true;
}
function fillSuketConclusionAndFollowUp_(body, conclusion, followUp) {
  const found = findSuketActivityTable_(body);
  if (!found) return false;
  const table = found.table;
  let labelRow = -1, conclusionCol = -1, followCol = -1;
  for (let r = found.headerRow + 1; r < table.getNumRows(); r++) {
    const row = table.getRow(r);
    for (let c = 0; c < row.getNumCells(); c++) {
      const txt = String(row.getCell(c).getText() || '').toLowerCase().replace(/\s+/g,' ').trim();
      if (txt === 'kesimpulan') { labelRow = r; conclusionCol = c; }
      if (txt === 'rencana tindak lanjut') { labelRow = r; followCol = c; }
    }
  }
  if (labelRow < 0 || labelRow + 1 >= table.getNumRows()) return false;
  const valueRow = table.getRow(labelRow + 1);
  const cCell = conclusionCol >= 0 && conclusionCol < valueRow.getNumCells() ? valueRow.getCell(conclusionCol) : null;
  const fCell = followCol >= 0 && followCol < valueRow.getNumCells() ? valueRow.getCell(followCol) : null;
  if (cCell) setSuketTableCellText_(cCell, conclusion, 9.5);
  if (fCell) setSuketTableCellText_(fCell, followUp, 9.5);
  return !!(cCell && fCell);
}

function formatSuketLayout_(body) {
  // Use a readable sans-serif font for the generated content while preserving
  // the original letterhead artwork and the template's wording.
  const tables = body.getTables();
  const activity = findSuketActivityTable_(body);
  if (activity) {
    const table = activity.table;
    // Make the activity row tall enough for a legible photo and multi-line text.
    if (activity.dataRow < table.getNumRows()) table.getRow(activity.dataRow).setMinimumHeight(155);
    for (let r = activity.headerRow; r < table.getNumRows(); r++) {
      const row = table.getRow(r);
      for (let c = 0; c < row.getNumCells(); c++) {
        const cell = row.getCell(c);
        cell.setPaddingTop(3); cell.setPaddingBottom(3); cell.setPaddingLeft(4); cell.setPaddingRight(4);
        for (let ci = 0; ci < cell.getNumChildren(); ci++) {
          const child = cell.getChild(ci);
          if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
            const para = child.asParagraph();
            para.setLineSpacing(1.0);
            para.setSpacingBefore(1); para.setSpacingAfter(1);
            if (r === activity.headerRow) para.editAsText().setFontFamily('Arial').setFontSize(11).setBold(true);
            else para.editAsText().setFontFamily('Arial').setFontSize(9.5);
          }
        }
      }
    }
  }

  // Increase breathing room in the two signature areas; keep the principal's
  // existing signature/stamp and names in the template unchanged.
  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    for (let r = 0; r < table.getNumRows(); r++) {
      const row = table.getRow(r);
      for (let c = 0; c < row.getNumCells(); c++) {
        const cell = row.getCell(c);
        const txt = String(cell.getText() || '').toLowerCase();
        if (txt.indexOf('pelaksana kegiatan') !== -1 || txt.indexOf('kepala puskesmas') !== -1) {
          cell.setPaddingTop(2); cell.setPaddingBottom(2); cell.setPaddingLeft(4); cell.setPaddingRight(4);
          for (let ci = 0; ci < cell.getNumChildren(); ci++) {
            const child = cell.getChild(ci);
            if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
              const para = child.asParagraph();
              para.setLineSpacing(1.0);
              para.setSpacingBefore(0); para.setSpacingAfter(1);
              para.editAsText().setFontFamily('Arial').setFontSize(10.5);
            }
          }
        }
      }
    }
  }
}

function formatTanggalIndonesia_(dateValue) {
  const d = dateValue instanceof Date ? dateValue : new Date(dateValue);
  if (isNaN(d.getTime())) return String(dateValue || '');
  const days = ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
  const months = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  return days[d.getDay()] + ', ' + d.getDate() + ' ' + months[d.getMonth()] + ' ' + d.getFullYear();
}
function setSuketSignatureImageSize_(image, targetWidth, targetHeight) {
  const originalWidth = Number(image.getWidth()) || targetWidth;
  const originalHeight = Number(image.getHeight()) || targetHeight;
  const scale = Math.min(targetWidth / originalWidth, targetHeight / originalHeight);
  image.setWidth(Math.round(originalWidth * scale));
  image.setHeight(Math.round(originalHeight * scale));
}

function insertSuketImageAtMarker_(body, fileId, markers, fallbackText) {
  let found = null;
  for (let i = 0; i < markers.length && !found; i++) {
    const pattern = String(markers[i]).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    found = body.findText(pattern);
  }
  if (!found) return false;
  let element = found.getElement();
  const textElement = element.asText();
  textElement.deleteText(found.getStartOffset(), found.getEndOffsetInclusive());
  while (element && element.getType && element.getType() !== DocumentApp.ElementType.PARAGRAPH) element = element.getParent();
  if (!element) return false;
  const paragraph = element.asParagraph();
  paragraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  if (fileId) {
    const image = paragraph.appendInlineImage(DriveApp.getFileById(String(fileId)).getBlob());
    setSuketSignatureImageSize_(image, 300, 190);
  } else if (fallbackText) {
    paragraph.appendText(fallbackText);
  }
  return true;
}

function insertEmployeeSignature_(body, signatureFileId, employeeName) {
  if (!signatureFileId) return false;
  const blob = DriveApp.getFileById(signatureFileId).getBlob();
  const markers = ['(tanda tangan pegawai)', '(tanda tangan pelaksana)', '(ttd pegawai)', '{{TANDA_TANGAN}}', '{{TTD_PELAKSANA}}'];
  let anchor = null;
  // Prioritaskan placeholder tanda tangan agar gambar ditempatkan tepat pada slot template.
  for (let i = 0; i < markers.length && !anchor; i++) {
    const escaped = markers[i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    anchor = body.findText(escaped);
  }
  if (anchor) {
    const markerText = anchor.getElement().asText();
    markerText.deleteText(anchor.getStartOffset(), anchor.getEndOffsetInclusive());
    let para = anchor.getElement();
    while (para && para.getType && para.getType() !== DocumentApp.ElementType.PARAGRAPH) para = para.getParent();
    if (!para) return false;
    const p = para.asParagraph();
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    const image = p.appendInlineImage(blob);
    setSuketSignatureImageSize_(image, 178, 68);
    return true;
  }
  // Fallback: cari nama pegawai pada blok tanda tangan dan sisipkan gambar tepat di atasnya.
  const pattern = String(employeeName || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  if (!pattern) return false;
  let match = body.findText(pattern), found = null;
  while (match) { found = match; match = body.findText(pattern, match); }
  if (!found) return false;
  let element = found.getElement();
  while (element && element.getType && element.getType() !== DocumentApp.ElementType.PARAGRAPH) element = element.getParent();
  if (!element || element.getType() !== DocumentApp.ElementType.PARAGRAPH) return false;
  const nameParagraph = element.asParagraph();
  const parent = nameParagraph.getParent();
  const index = parent.getChildIndex(nameParagraph);
  const signatureParagraph = parent.insertParagraph(index, '');
  signatureParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  signatureParagraph.setSpacingBefore(0);
  signatureParagraph.setSpacingAfter(0);
  signatureParagraph.setLineSpacing(1.0);
  const image = signatureParagraph.appendInlineImage(blob);
  setSuketSignatureImageSize_(image, 178, 68);
  nameParagraph.setSpacingBefore(0);
  nameParagraph.setSpacingAfter(0);
  nameParagraph.setLineSpacing(1.0);
  return true;
}

function englishDateForTemplate_(dateValue) {
  const d = dateValue instanceof Date ? dateValue : new Date(dateValue);
  if (isNaN(d.getTime())) return '';
  const days = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
  const months = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return days[d.getDay()] + ', ' + d.getDate() + ' ' + months[d.getMonth()] + ' ' + d.getFullYear();
}

function generateSuketPdf(password, attendanceId) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const entry = getTjAttendanceById_(attendanceId);
  if (!entry) throw new Error('Data presensi tidak ditemukan.');
  if (entry.item.status !== 'Disetujui' && entry.item.status !== 'PDF terbit') throw new Error('SUKET hanya dapat diterbitkan setelah presensi disetujui admin.');
  if (entry.item.suketPdfId && entry.item.suketPdfUrl && entry.item.status === 'PDF terbit') return {success:true,message:'SUKET ini sudah pernah diterbitkan.',pdfUrl:entry.item.suketPdfUrl};
  const activityFound = getTjActivityById_(entry.item.activityId);
  if (!activityFound) throw new Error('Data kegiatan tidak ditemukan.');
  const template = entry.item.jenisSurat === 'NON_KEDINASAN' ? getNonKedinasanSuketTemplateFile_() : getNativeSuketTemplateFile_();
  const folders = getTjFolders_();
  const safeName = entry.item.name.replace(/[^A-Za-z0-9_-]/g,'_').slice(0,70);
  const dateStamp = Utilities.formatDate(new Date(),'Asia/Jakarta','yyyyMMdd');
  const docCopy = template.makeCopy((entry.item.jenisSurat === 'NON_KEDINASAN' ? 'DRAF SUKET NON KEDINASAN - ' : 'DRAF SUKET TJ - ') + safeName + ' - ' + dateStamp, folders.docs);
  let pdfFile = null;
  try {
    const doc = DocumentApp.openById(docCopy.getId());
    const body = doc.getBody();
    const employee = {name:entry.item.name, nip:entry.item.nip, rank:entry.item.rank, position:entry.item.position};
    const activity = activityFound.item;
    const activityDateParts = String(activity.date || '').split('-').map(Number);
    const activityDate = activityDateParts.length === 3 ? new Date(activityDateParts[0], activityDateParts[1]-1, activityDateParts[2], 12, 0, 0) : new Date(activity.date);
    const humanDate = formatTanggalIndonesia_(activityDate);
    const englishDate = englishDateForTemplate_(activityDate);
    // The current Word template contains literal English dates, not placeholders.
    if (englishDate) {
      replaceTemplateText_(body, englishDate, humanDate);
      replaceTemplateText_(body, 'Lendah, ' + englishDate, 'Lendah, ' + humanDate);
    }
    replaceTemplateText_(body, '(diisi nama pegawai)', employee.name);
    replaceTemplateText_(body, '(disi NIP Pegawai, kosongi jika pegawai tidak punya NIP)', employee.nip);
    replaceTemplateText_(body, '(di isi Pangkat dan golongan)', employee.rank);
    replaceTemplateText_(body, '(di isi nama jabatan)', employee.position);
    replaceTemplateText_(body, '(di isi nama instansi)', entry.item.agency || 'UPT Puskesmas Lendah I');
    replaceTemplateText_(body, '(di isi hari dan tanggal kegiatan)', humanDate);
    replaceTemplateText_(body, '(di judul event/kegiatan                              )', activity.title);
    if (entry.item.jenisSurat === 'NON_KEDINASAN') {
      replaceTemplateText_(body, '(diisi keperluan)', activity.title);
      replaceTemplateText_(body, '(keperluan)', activity.title);
      replaceTemplateText_(body, '(nama/judul kegiatan)', activity.title);
    }
    replaceTemplateText_(body, '(di judul event/kegiatan)', activity.title);
    replaceTemplateText_(body, '(di lokasi kegiatan)', activity.location);
    replaceTemplateText_(body, '(tgl kegiatan)', humanDate);
    replaceTemplateText_(body, '(nama pegawai)', employee.name);
    replaceTemplateText_(body, '(pangkat/gol (jika ada))', employee.rank);
    replaceTemplateText_(body, '(NIP (jika ada))', employee.nip);
    const photoInserted = insertDocumentationPhotosInTemplate_(body, entry.item.selfieFileId || '', entry.item.activityPhotoFileId || entry.item.photoFileId || '');
    const summaryInserted = fillSuketConclusionAndFollowUp_(body, entry.item.conclusion || '', entry.item.followUp || '');
    if (!summaryInserted) throw new Error('Bagian Kesimpulan dan Rencana Tindak Lanjut pada template tidak ditemukan.');
    if (!photoInserted && (entry.item.selfieFileId || entry.item.activityPhotoFileId || entry.item.photoFileId)) throw new Error('Foto dokumentasi tersimpan, tetapi posisi kolom Dokumentasi pada template tidak ditemukan.');
    replaceTemplateText_(body, '(dokumentasi 1)', '');
    replaceTemplateText_(body, '(dokumentasi 2)', '');
    replaceTemplateText_(body, '(di isi kesimpulan)', entry.item.conclusion || '');
    replaceTemplateText_(body, '(kesimpulan)', entry.item.conclusion || '');
    replaceTemplateText_(body, '(di isi rencana tindak lanjut)', entry.item.followUp || '');
    replaceTemplateText_(body, '(rencana tindak lanjut)', entry.item.followUp || '');
    const signatureInserted = insertEmployeeSignature_(body, entry.item.signatureFileId, employee.name);
    if (!signatureInserted) throw new Error('Tanda tangan pegawai tidak berhasil disematkan ke template. Periksa apakah nama pegawai muncul pada blok tanda tangan template.');
    formatSuketLayout_(body);
    // Rapikan blok penandatangan agar identitas pelaksana tidak terdorong ke halaman berikutnya.
    body.getParagraphs().forEach(function(p) {
      var tx = String(p.getText() || '').toLowerCase();
      if (tx.indexOf('demikian surat keterangan') === 0 ||
          tx.indexOf('mengetahui') === 0 ||
          tx.indexOf('kepala puskesmas') !== -1 ||
          tx.indexOf('pelaksana kegiatan') !== -1) {
        p.setSpacingBefore(0); p.setSpacingAfter(0); p.setLineSpacing(1.0);
      }
    });
    // Template asli tidak diubah; dokumen kerja dan PDF disimpan sebagai salinan terpisah.
    doc.saveAndClose();
    const pdfBlob = DriveApp.getFileById(docCopy.getId()).getAs(MimeType.PDF).setName((entry.item.jenisSurat === 'NON_KEDINASAN' ? 'SUKET_NON_KEDINASAN_' : 'SUKET_TJ_') + safeName + '_' + dateStamp + '.pdf');
    pdfFile = folders.pdfs.createFile(pdfBlob);
    pdfFile.setDescription('Laporan Kegiatan SUKET final — akses terbatas. Diterbitkan setelah persetujuan admin.');
    const sheet = getTjAttendanceSheet_();
    const current = getTjAttendanceById_(attendanceId);
    const row = current.row.slice();
    row[15] = 'PDF terbit'; row[21] = docCopy.getId(); row[22] = pdfFile.getId(); row[23] = pdfFile.getUrl(); row[24] = new Date();
    sheet.getRange(current.rowNumber,1,1,TJ_ATTENDANCE_HEADERS.length).setValues([row]);
    logTjAudit_('Terbitkan SUKET PDF', attendanceId, pdfFile.getName());
    return {success:true,message:'SUKET PDF berhasil diterbitkan dan disimpan pada arsip terbatas.',pdfUrl:pdfFile.getUrl(),docUrl:docCopy.getUrl()};
  } catch (err) {
    // Keep a failed working copy in the restricted folder for diagnosis; no public sharing is enabled.
    console.error('Generate SUKET gagal: ' + err.message);
    if (pdfFile) { try { pdfFile.setTrashed(true); } catch (e) {} }
    throw new Error('Gagal menerbitkan SUKET: ' + err.message);
  }
}

// API-compatible quick access + read-only activity list; individual attendance details stay admin-only.
function getPresensiApiSummary_() {
  const items = getPresensiActivitiesPublic();
  return {activities:items.map(function(a){ return {id:a.id,title:a.title,date:a.date,startTime:a.startTime,endTime:a.endTime,location:a.location,status:a.status}; }),total:items.length};
}



// =====================================================================
// MODUL MANDIRI REKAP CUTI LENSA.ID — READ ONLY, TANPA LOGIN
// Database master pegawai: spreadsheet yang ditentukan pemilik.
// Modul ini TIDAK membuat/mengubah sheet, baris, atau kolom apa pun.
// =====================================================================
const REKAP_CUTI_MASTER_ID_PROP = 'REKAP_CUTI_MASTER_ID';
const REKAP_CUTI_SHEETS = {
  PNS: 'PNS',
  PPPK: 'PPPK',
  PPPK_PARUH_WAKTU: 'PPPK Paruh waktu',
  BLUD: 'BLUD'
};

function rekapCutiNormalizeHeader_(value) {
  return String(value || '').toLowerCase().trim()
    .replace(/[._\-\/]/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/[^a-z0-9 ]/g, '');
}

function rekapCutiFindHeader_(sheet) {
  const lastRow = Math.min(Math.max(sheet.getLastRow(), 1), 12);
  const lastCol = sheet.getLastColumn();
  if (!lastCol) throw new Error('Sheet "' + sheet.getName() + '" belum memiliki kolom.');
  const scan = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const aliases = {
    name: ['nama', 'nama pegawai', 'nama lengkap', 'name'],
    nip: ['nip', 'nik'],
    noBlud: ['no blud', 'nomor blud', 'no. blud', 'nomor induk blud', 'id blud'],
    status: ['status', 'status pegawai', 'status bekerja', 'keadaan pegawai'],
    position: ['jabatan', 'jabatan saat ini', 'posisi'],
    rank: ['pangkat golongan', 'pangkat', 'golongan', 'pangkat/golongan'],
    unit: ['unit kerja', 'ruang', 'unit', 'instansi'],
    employeeStatus: ['status kepegawaian', 'jenis pegawai', 'kategori pegawai']
  };
  for (let r = 0; r < scan.length; r++) {
    const normalized = scan[r].map(rekapCutiNormalizeHeader_);
    const indexes = {};
    Object.keys(aliases).forEach(function(key) {
      indexes[key] = normalized.findIndex(function(cell) {
        return aliases[key].some(function(alias) { return rekapCutiNormalizeHeader_(alias) === cell; });
      });
    });
    if (indexes.name >= 0) return {row: r + 1, indexes: indexes};
  }
  throw new Error('Header nama pegawai tidak ditemukan pada sheet "' + sheet.getName() + '". Pastikan ada kolom Nama atau Nama Pegawai.');
}

function rekapCutiGetSheet_(category) {
  const sheetName = REKAP_CUTI_SHEETS[String(category || '')];
  if (!sheetName) throw new Error('Kelompok kepegawaian tidak dikenal.');
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(REKAP_CUTI_MASTER_ID_PROP));
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet "' + sheetName + '" tidak ditemukan pada database master pegawai.');
  return {sheet: sheet, meta: rekapCutiFindHeader_(sheet)};
}

function rekapCutiReadEmployee_(table, rowNumber, values) {
  const idx = table.meta.indexes;
  function val(key) {
    const col = idx[key];
    return col == null || col < 0 ? '' : String(values[col] || '').trim();
  }
  const name = val('name');
  if (!name) return null;
  return {
    key: table.sheet.getName() + ':' + rowNumber,
    rowNumber: rowNumber,
    category: table.sheet.getName(),
    name: name,
    nip: val('nip'),
    noBlud: val('noBlud'),
    employmentStatus: val('employeeStatus') || table.sheet.getName(),
    workStatus: val('status') || 'Belum ada informasi status kerja',
    position: val('position'),
    rank: val('rank'),
    unit: val('unit')
  };
}

function getRekapCutiRoster(category) {
  const table = rekapCutiGetSheet_(category);
  const lastRow = table.sheet.getLastRow();
  if (lastRow <= table.meta.row) return [];
  const rows = table.sheet.getRange(table.meta.row + 1, 1, lastRow - table.meta.row, table.sheet.getLastColumn()).getDisplayValues();
  return rows.map(function(row, i) {
    return rekapCutiReadEmployee_(table, table.meta.row + 1 + i, row);
  }).filter(Boolean).sort(function(a, b) { return a.name.localeCompare(b.name, 'id'); });
}

function getRekapCutiEmployeeDetail(category, employeeKey) {
  const match = String(employeeKey || '').match(/^([^:]+):(\d+)$/);
  if (!match) throw new Error('Identitas pegawai tidak valid. Silakan buka ulang daftar pegawai.');
  const table = rekapCutiGetSheet_(category);
  if (match[1] !== table.sheet.getName()) throw new Error('Kelompok pegawai tidak sesuai.');
  const rowNumber = Number(match[2]);
  if (rowNumber <= table.meta.row || rowNumber > table.sheet.getLastRow()) throw new Error('Data pegawai tidak ditemukan. Muat ulang daftar.');
  const values = table.sheet.getRange(rowNumber, 1, 1, table.sheet.getLastColumn()).getDisplayValues()[0];
  const employee = rekapCutiReadEmployee_(table, rowNumber, values);
  if (!employee) throw new Error('Nama pegawai pada baris tersebut kosong.');
  return employee;
}



// =====================================================================
// REKAP CUTI — PENYIMPANAN RIWAYAT DAN DOKUMEN (ADMIN ONLY)
// Data transaksi disimpan pada database aplikasi utama, terpisah dari
// spreadsheet master pegawai yang hanya dibaca.
// =====================================================================
const REKAP_CUTI_RECORD_SHEET = 'RIWAYAT_CUTI_PEGAWAI';
const REKAP_CUTI_DRIVE_FOLDER = 'ARSIP_DOKUMEN_CUTI_LENSA';

function getRekapCutiRecordSheet_() {
  const ss = getDatabase_();
  let sh = ss.getSheetByName(REKAP_CUTI_RECORD_SHEET);
  const headers = ['ID','KATEGORI','KUNCI_PEGAWAI','NAMA_PEGAWAI','NIP','TANGGAL_MULAI','TANGGAL_SELESAI','JENIS_CUTI','STATUS','KETERANGAN','FILE_PERMOHONAN_ID','FILE_PERMOHONAN_URL','FILE_PERSETUJUAN_ID','FILE_PERSETUJUAN_URL','DIBUAT_PADA','DIPERBARUI_PADA'];
  if (!sh) {
    sh = ss.insertSheet(REKAP_CUTI_RECORD_SHEET);
    sh.getRange(1,1,1,headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#0878ad').setFontColor('#ffffff');
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,headers.length).setValues([headers]);
  }
  return sh;
}

function getRekapCutiDriveFolder_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('REKAP_CUTI_DRIVE_FOLDER_ID');
  if (savedId) {
    try { return DriveApp.getFolderById(savedId); } catch (e) {}
  }
  const folder = DriveApp.createFolder(REKAP_CUTI_DRIVE_FOLDER);
  props.setProperty('REKAP_CUTI_DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

function saveRekapCutiDocument_(dataUrl, fileName, mimeType) {
  if (!dataUrl) return {id:'',url:''};
  const match = String(dataUrl).match(/^data:([^;]+);base64,([\s\S]+)$/);
  if (!match) throw new Error('Format dokumen tidak valid.');
  const mime = match[1];
  const allowed = ['application/pdf','image/jpeg','image/png'];
  if (allowed.indexOf(mime) < 0) throw new Error('Dokumen hanya boleh PDF, JPG, atau PNG.');
  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length > 8 * 1024 * 1024) throw new Error('Ukuran setiap dokumen maksimal 8 MB.');
  const safeName = String(fileName || 'dokumen-cuti').replace(/[\\\\/:*?"<>|]/g,'_').slice(0,100);
  const blob = Utilities.newBlob(bytes, mime, safeName);
  const file = getRekapCutiDriveFolder_().createFile(blob);
  return {id:file.getId(),url:file.getUrl()};
}

function getRekapCutiRecords(category, employeeKey) {
  const sh = getRekapCutiRecordSheet_();
  if (sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2,1,sh.getLastRow()-1,16).getDisplayValues();
  return rows.filter(function(r){ return r[1] === category && r[2] === employeeKey; })
    .map(function(r){
      return {id:r[0],category:r[1],employeeKey:r[2],name:r[3],nip:r[4],startDate:r[5],endDate:r[6],leaveType:r[7],status:r[8],notes:r[9],requestUrl:r[11],approvalUrl:r[13],requestFileId:r[10],approvalFileId:r[12]};
    }).sort(function(a,b){return String(b.startDate).localeCompare(String(a.startDate));});
}

function saveRekapCutiRecord(password, data) {
  if (!checkAdmin(password)) throw new Error('Password admin salah atau sesi tidak valid.');
  if (!data || !data.category || !data.employeeKey || !data.startDate || !data.leaveType) throw new Error('Pegawai, tanggal mulai, dan jenis cuti wajib diisi.');
  const employee = getRekapCutiEmployeeDetail(data.category, data.employeeKey);
  const sh = getRekapCutiRecordSheet_();
  const rows = sh.getLastRow() > 1 ? sh.getRange(2,1,sh.getLastRow()-1,16).getValues() : [];
  const id = String(data.id || Utilities.getUuid());
  const existingIndex = rows.findIndex(function(r){return String(r[0])===id;});
  let requestFileId = '', requestUrl = '', approvalFileId = '', approvalUrl = '';
  if (existingIndex >= 0) {
    requestFileId = String(rows[existingIndex][10] || '');
    requestUrl = String(rows[existingIndex][11] || '');
    approvalFileId = String(rows[existingIndex][12] || '');
    approvalUrl = String(rows[existingIndex][13] || '');
  }
  if (data.requestFile && data.requestFile.dataUrl) {
    const f = saveRekapCutiDocument_(data.requestFile.dataUrl,data.requestFile.name,data.requestFile.mimeType);
    requestFileId=f.id; requestUrl=f.url;
  }
  if (data.approvalFile && data.approvalFile.dataUrl) {
    const f = saveRekapCutiDocument_(data.approvalFile.dataUrl,data.approvalFile.name,data.approvalFile.mimeType);
    approvalFileId=f.id; approvalUrl=f.url;
  }
  const now = new Date();
  const record = [id,data.category,data.employeeKey,employee.name,employee.nip,data.startDate,data.endDate||'',data.leaveType,data.status||'Selesai',data.notes||'',requestFileId,requestUrl,approvalFileId,approvalUrl,existingIndex>=0?rows[existingIndex][14]:now,now];
  if (existingIndex >= 0) sh.getRange(existingIndex+2,1,1,16).setValues([record]);
  else sh.appendRow(record);
  return {success:true,id:id};
}

function deleteRekapCutiRecord(password, recordId) {
  if (!checkAdmin(password)) throw new Error('Password admin salah atau sesi tidak valid.');
  const sh = getRekapCutiRecordSheet_();
  if (sh.getLastRow() < 2) throw new Error('Riwayat cuti tidak ditemukan.');
  const rows = sh.getRange(2,1,sh.getLastRow()-1,16).getValues();
  const i = rows.findIndex(function(r){return String(r[0])===String(recordId);});
  if (i < 0) throw new Error('Riwayat cuti tidak ditemukan.');
  [rows[i][10],rows[i][12]].forEach(function(fileId){
    if(fileId){try{DriveApp.getFileById(String(fileId)).setTrashed(true);}catch(e){}}
  });
  sh.deleteRow(i+2);
  return {success:true};
}


function getRekapCutiHolidayDates(year){
  const y=Number(year)||new Date().getFullYear();
  const out=[];
  try {
    const cal=CalendarApp.getCalendarById('id.indonesian#holiday@group.v.calendar.google.com');
    if(cal){const events=cal.getEvents(new Date(y,0,1),new Date(y+1,0,1));events.forEach(function(ev){const d=ev.getStartTime();out.push(Utilities.formatDate(d,'Asia/Jakarta','yyyy-MM-dd'));});}
  } catch(e) { console.warn('Kalender hari libur tidak dapat dibaca: '+e.message); }
  return Array.from(new Set(out));
}

const REKAP_CUTI_BALANCE_SHEET = 'HAK_CUTI_PEGAWAI';
function getRekapCutiBalanceSheet_(){
 const ss=getDatabase_();let sh=ss.getSheetByName(REKAP_CUTI_BALANCE_SHEET) || ss.getSheetByName('SALDO_CUTI_PEGAWAI');
 const headers=['ID','KATEGORI','KUNCI_PEGAWAI','NAMA_PEGAWAI','NIP','TAHUN','JENIS_CUTI','HAK_HARI','KETERANGAN','DIPERBARUI_PADA'];
 if(!sh){sh=ss.insertSheet(REKAP_CUTI_BALANCE_SHEET);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#0878ad').setFontColor('#ffffff');}
 return sh;
}
function getRekapCutiBalances(category,employeeKey,year){
 const sh=getRekapCutiBalanceSheet_();if(sh.getLastRow()<2)return [];
 const yr=Number(year)||new Date().getFullYear();
 return sh.getRange(2,1,sh.getLastRow()-1,10).getValues().filter(function(r){return String(r[1])===String(category)&&String(r[2])===String(employeeKey)&&Number(r[5])===yr;})
 .map(function(r){return {id:String(r[0]),leaveType:String(r[6]),days:Number(r[7])||0,notes:String(r[8]||''),year:Number(r[5])};});
}
function saveRekapCutiBalance(password,data){
 if(!checkAdmin(password))throw new Error('Password admin salah atau sesi tidak valid.');
 if(!data||!data.category||!data.employeeKey||!data.leaveType)throw new Error('Data pegawai dan jenis cuti wajib diisi.');
 const year=Number(data.year),days=Number(data.days);
 if(!Number.isInteger(year)||year<2020||year>2100)throw new Error('Tahun pencatatan tidak valid.');
 if(!Number.isFinite(days)||days<0||days>3650)throw new Error('Hak cuti (hari) harus berupa angka 0 sampai 3650.');
 const emp=getRekapCutiEmployeeDetail(data.category,data.employeeKey);
 const sh=getRekapCutiBalanceSheet_(),rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,10).getValues():[];
 const idx=rows.findIndex(function(r){return String(r[1])===String(data.category)&&String(r[2])===String(data.employeeKey)&&Number(r[5])===year&&String(r[6])===String(data.leaveType);});
 const identity = String(data.category)==='BLUD' ? (emp.noBlud || '') : (emp.nip || '');
 const rec=[idx>=0?rows[idx][0]:Utilities.getUuid(),data.category,data.employeeKey,emp.name,identity,year,data.leaveType,days,String(data.notes||''),new Date()];
 if(idx>=0)sh.getRange(idx+2,1,1,10).setValues([rec]);else sh.appendRow(rec);
 return {success:true};
}



// =====================================================================
// MODUL REKAP TURUN JAGA — data transaksi terpisah dari modul lain
// Satu catatan kegiatan = 1 TJ. CRUD tanpa login sesuai kebutuhan pemilik.
// =====================================================================
const REKAP_TJ_SHEET = 'REKAP_TURUN_JAGA';
function getRekapTJSheet_(){
  const ss=getDatabase_(); let sh=ss.getSheetByName(REKAP_TJ_SHEET);
  const h=['ID','KATEGORI','KUNCI_PEGAWAI','NAMA_PEGAWAI','TANGGAL_KEGIATAN','NAMA_KEGIATAN','KETERANGAN','STATUS_PENGAMBILAN','TANGGAL_DIAMBIL','DIBUAT_PADA','DIPERBARUI_PADA'];
  if(!sh){sh=ss.insertSheet(REKAP_TJ_SHEET);sh.getRange(1,1,1,h.length).setValues([h]);sh.setFrozenRows(1);sh.getRange(1,1,1,h.length).setFontWeight('bold').setBackground('#0878ad').setFontColor('#fff');}
  return sh;
}
function getRekapTJRoster(category){ return getRekapCutiRoster(category).map(function(e){return {key:e.key,category:e.category,name:e.name};}); }
function getRekapTJRecords(category,key){
  const sh=getRekapTJSheet_(); if(sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,11).getValues().filter(r=>String(r[1])===String(category)&&String(r[2])===String(key)).map(function(r){return {id:String(r[0]),category:String(r[1]),employeeKey:String(r[2]),name:String(r[3]),date:r[4] instanceof Date?Utilities.formatDate(r[4],Session.getScriptTimeZone(),'yyyy-MM-dd'):String(r[4]||''),activity:String(r[5]||''),notes:String(r[6]||''),status:String(r[7]||'Belum diambil'),takenDate:r[8] instanceof Date?Utilities.formatDate(r[8],Session.getScriptTimeZone(),'yyyy-MM-dd'):String(r[8]||'')};}).sort((a,b)=>String(b.date).localeCompare(String(a.date)));
}
function saveRekapTJRecord(data){
  if(!data||!data.category||!data.employeeKey||!data.date||!String(data.activity||'').trim())throw new Error('Tanggal dan nama kegiatan wajib diisi.');
  const emp=getRekapCutiEmployeeDetail(data.category,data.employeeKey), sh=getRekapTJSheet_();
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,11).getValues():[]; const id=String(data.id||Utilities.getUuid());
  const idx=rows.findIndex(r=>String(r[0])===id); const old=idx>=0?rows[idx]:null;
  const status=String(data.status||'Belum diambil'); if(!['Belum diambil','Sudah diambil'].includes(status))throw new Error('Status pengambilan tidak valid.');
  const now=new Date(), rec=[id,data.category,data.employeeKey,emp.name,data.date,String(data.activity).trim(),String(data.notes||''),status,status==='Sudah diambil'?(data.takenDate||old&&old[8]||now):'',old?old[9]:now,now];
  if(idx>=0)sh.getRange(idx+2,1,1,11).setValues([rec]);else sh.appendRow(rec);
  return {success:true,id:id};
}
function setRekapTJStatus(id,status){
  if(!['Belum diambil','Sudah diambil'].includes(String(status)))throw new Error('Status tidak valid.');
  const sh=getRekapTJSheet_();if(sh.getLastRow()<2)throw new Error('Catatan TJ tidak ditemukan.');
  const ids=sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues().flat();const i=ids.findIndex(x=>x===String(id));if(i<0)throw new Error('Catatan TJ tidak ditemukan.');
  sh.getRange(i+2,8).setValue(status);sh.getRange(i+2,9).setValue(status==='Sudah diambil'?new Date():'');sh.getRange(i+2,11).setValue(new Date());return {success:true};
}
function deleteRekapTJRecord(id){
  const sh=getRekapTJSheet_();if(sh.getLastRow()<2)throw new Error('Catatan TJ tidak ditemukan.');const ids=sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues().flat();const i=ids.findIndex(x=>x===String(id));if(i<0)throw new Error('Catatan TJ tidak ditemukan.');sh.deleteRow(i+2);return {success:true};
}


// =====================================================================
// MODUL TAMBAHAN SUKET LENSA: TURUN JAGA & GANGGUAN SISTEM
// Satu penerbitan SUKET TURUN JAGA mengonsumsi tepat satu hak TJ FIFO.
// =====================================================================
const SUKET_TJ_TEMPLATE_ID_V2_PROP = 'SUKET_TJ_TEMPLATE_ID_V2';
const SUKET_GANGGUAN_TEMPLATE_ID_V2_PROP = 'SUKET_GANGGUAN_TEMPLATE_ID_V2';
const SUKET_STANDALONE_SHEET_V2 = 'SUKET_PENGAJUAN_MANDIRI';
function getStandaloneSuketSheetV2_(){
  const ss=getDatabase_(); let sh=ss.getSheetByName(SUKET_STANDALONE_SHEET_V2);
  const h=['ID','JENIS','KUNCI_PEGAWAI','NAMA','NIP','PANGKAT_GOLONGAN','JABATAN','TANGGAL','JUDUL_KEGIATAN','LOKASI','KESIMPULAN','RENCANA_TINDAK_LANJUT','KENDALA','BUKTI_FILE_ID','BUKTI_URL','TJ_RECORD_ID','STATUS','DOC_ID','PDF_ID','PDF_URL','DIBUAT_PADA','DITERBITKAN_PADA','SWAFOTO_FILE_ID','FOTO_KEGIATAN_FILE_ID','TANDA_TANGAN_FILE_ID','CATATAN_ADMIN'];
  if(!sh){sh=ss.insertSheet(SUKET_STANDALONE_SHEET_V2);sh.getRange(1,1,1,h.length).setValues([h]);sh.setFrozenRows(1);}
  // Tambahkan kolom baru di ujung agar data historis tidak bergeser.
  if(sh.getMaxColumns()<h.length)sh.insertColumnsAfter(sh.getMaxColumns(),h.length-sh.getMaxColumns());
  const existing=sh.getRange(1,1,1,h.length).getValues()[0];
  h.forEach(function(v,i){if(!existing[i])sh.getRange(1,i+1).setValue(v);});
  sh.getRange(1,1,1,h.length).setFontWeight('bold').setBackground('#0878ad').setFontColor('#fff');
  return sh;
}
function submitStandaloneSuketV2(data){
  data=data||{}; const jenis=String(data.jenis||'').toUpperCase();
  if(!['TURUN_JAGA','GANGGUAN_SISTEM'].includes(jenis))throw new Error('Jenis SUKET tidak dikenali.');
  const employee=getEmployeeDetails(String(data.employeeKey||'').trim());
  const tanggal=String(data.tanggal||'').trim(); if(!/^\d{4}-\d{2}-\d{2}$/.test(tanggal))throw new Error('Tanggal kegiatan wajib diisi.');
  const judul=String(data.judul||'').trim(), lokasi=String(data.lokasi||'').trim();
  const kesimpulan=String(data.kesimpulan||'').trim(), tindak=String(data.tindakLanjut||'').trim(), kendala=String(data.kendala||'').trim();
  if(jenis==='TURUN_JAGA'&&(!judul||!lokasi||!kesimpulan||!tindak))throw new Error('Nama kegiatan, lokasi, kesimpulan, dan rencana tindak lanjut wajib diisi.');
  if(jenis==='GANGGUAN_SISTEM'&&!kendala)throw new Error('Kendala/permasalahan wajib diisi.');
  if(!String(data.signatureDataUrl||''))throw new Error('Tanda tangan digital wajib diisi.');
  if(data.consent!==true)throw new Error('Pernyataan kebenaran data wajib dicentang.');
  const lock=LockService.getScriptLock(); if(!lock.tryLock(20000))throw new Error('Sistem sedang memproses pengajuan lain. Coba kembali.');
  let evidenceId='', selfieId='', activityPhotoId='', signatureId='';
  try{
    const sh=getStandaloneSuketSheetV2_(); const id='SKT-'+Utilities.getUuid().replace(/-/g,'').slice(0,14).toUpperCase();
    const folders=getTjFolders_();
    if(data.buktiDataUrl)evidenceId=saveImageDataUrl_(data.buktiDataUrl,folders.photos,'BUKTI_GANGGUAN_'+id,false);
    if(data.selfieDataUrl)selfieId=saveImageDataUrl_(data.selfieDataUrl,folders.photos,'SELFIE_SUKET_'+id,false);
    if(data.activityPhotoDataUrl)activityPhotoId=saveImageDataUrl_(data.activityPhotoDataUrl,folders.photos,'FOTO_KEGIATAN_SUKET_'+id,false);
    signatureId=saveImageDataUrl_(data.signatureDataUrl,folders.signatures,'TTD_SUKET_'+id,true);
    const now=new Date(), dateObj=new Date(tanggal+'T12:00:00');
    // Pengajuan disimpan sebagai antrean; tidak memeriksa saldo TJ dan belum menerbitkan PDF.
    sh.appendRow([id,jenis,employee.key,employee.name,employee.nip||'',employee.rank||'',employee.position||'',dateObj,judul,lokasi,kesimpulan,tindak,kendala,evidenceId,evidenceId?DriveApp.getFileById(evidenceId).getUrl():'','', 'Menunggu Persetujuan', '', '', '', now, '', selfieId,activityPhotoId,signatureId]);
    return {success:true,id:id,message:'Pengajuan berhasil dikirim dan menunggu persetujuan admin.'};
  }catch(err){[evidenceId,selfieId,activityPhotoId,signatureId].filter(Boolean).forEach(function(fid){try{DriveApp.getFileById(fid).setTrashed(true);}catch(e){}});throw err;}
  finally{lock.releaseLock();}
}

function getStandaloneSuketFileUrlSafeV2_(fileId){
  if(!fileId)return '';
  try{return DriveApp.getFileById(String(fileId)).getUrl();}catch(e){return ''; }
}

function getStandaloneSuketAdminQueueV2(password){
  if(!checkAdmin(password))throw new Error('Password admin salah.');
  const sh=getStandaloneSuketSheetV2_();if(sh.getLastRow()<2)return [];
  // Tampilkan seluruh riwayat, bukan hanya antrean menunggu. Pengajuan yang sudah
  // diterbitkan tetap terlihat agar admin dapat membuka/mengunduh PDF kembali.
  return sh.getRange(2,1,sh.getLastRow()-1,26).getValues().map(function(r){return {id:String(r[0]),jenis:String(r[1]),name:String(r[3]),nip:String(r[4]||''),tanggal:r[7] instanceof Date?Utilities.formatDate(r[7],'Asia/Jakarta','dd MMM yyyy'):String(r[7]||''),judul:String(r[8]||''),kendala:String(r[12]||''),status:String(r[16]||''),pdfUrl:String(r[19]||''),key:String(r[2]||''),evidenceUrl:getStandaloneSuketFileUrlSafeV2_(r[13]),signatureUrl:getStandaloneSuketFileUrlSafeV2_(r[24]),selfieUrl:getStandaloneSuketFileUrlSafeV2_(r[22]),activityPhotoUrl:getStandaloneSuketFileUrlSafeV2_(r[23]),note:String(r[25]||'')};}).filter(x=>x.id).reverse();
}
function approveAndIssueStandaloneSuketV2(password,id){
  if(!checkAdmin(password))throw new Error('Password admin salah.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(20000))throw new Error('Sistem sedang memproses penerbitan lain.');
  let docCopy=null,pdfFile=null;
  try{
    const sh=getStandaloneSuketSheetV2_();const last=sh.getLastRow();if(last<2)throw new Error('Pengajuan tidak ditemukan.');
    const ids=sh.getRange(2,1,last-1,1).getDisplayValues().flat();const ix=ids.indexOf(String(id));if(ix<0)throw new Error('Pengajuan tidak ditemukan.');
    const rowNo=ix+2,r=sh.getRange(rowNo,1,1,25).getValues()[0];
    if(r[16]==='PDF terbit'&&r[19])return {success:true,pdfUrl:r[19],message:'SUKET ini sudah diterbitkan sebelumnya.'};
    if(!['Menunggu Persetujuan','Disetujui'].includes(String(r[16])))throw new Error('Status pengajuan tidak dapat diterbitkan.');
    const jenis=String(r[1]),employee=getEmployeeDetails(String(r[2]));const folders=getTjFolders_();
    const templateProps=PropertiesService.getScriptProperties();const templateId=jenis==='TURUN_JAGA'?templateProps.getProperty(SUKET_TJ_TEMPLATE_ID_V2_PROP):templateProps.getProperty(SUKET_GANGGUAN_TEMPLATE_ID_V2_PROP);
    const template=DriveApp.getFileById(templateId);if(template.getMimeType()!=='application/vnd.google-apps.document')throw new Error('Template harus berupa Google Dokumen.');
    const safe=employee.name.replace(/[^A-Za-z0-9_-]/g,'_').slice(0,60),stamp=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyyMMdd_HHmmss');
    docCopy=template.makeCopy('SUKET_'+jenis+'_'+safe+'_'+stamp,folders.docs);const doc=DocumentApp.openById(docCopy.getId()),body=doc.getBody();
    const human=formatTanggalIndonesia_(r[7] instanceof Date?r[7]:new Date(r[7]));
    const replacements={'(diisi nama pegawai)':employee.name,'(disi NIP Pegawai, kosongi jika pegawai tidak punya NIP)':employee.nip||'','(di isi Pangkat dan golongan)':employee.rank||'','(di isi nama jabatan)':employee.position||'','(di isi hari dan tanggal kegiatan)':human,'(tgl kegiatan)':human,'(nama pegawai)':employee.name,'(pangkat/gol (jika ada))':employee.rank||'','(NIP (jika ada))':employee.nip||'','(di judul event/kegiatan)':String(r[8]||r[12]||''),'(di isi dengan judul event/kegiatan)':String(r[8]||r[12]||''),'(di isi judul event/kegiatan)':String(r[8]||r[12]||''),'(di lokasi kegiatan)':String(r[9]||''),'(di isi lokasi kegiatan)':String(r[9]||''),'(di isi kendala/permasalahan)':String(r[12]||''),'(di isi Kesimpulan)':String(r[10]||''),'(Kesimpulan)':String(r[10]||''),'(di isi Rencana Tindak Lanjut)':String(r[11]||''),'(Rencana Tindak Lanjut)':String(r[11]||'')};
    Object.keys(replacements).forEach(k=>replaceTemplateText_(body,k,replacements[k]));
    // Dokumentasi disisipkan sebagai gambar inline sesuai struktur masing-masing template.
    // Template Gangguan Sistem hanya memiliki satu slot: (dokumentasi 1), untuk bukti dukung.
    if (jenis === 'GANGGUAN_SISTEM') {
      const evidencePlaced = insertSuketImageAtMarker_(body, r[13], ['(dokumentasi 1)','{{DOKUMENTASI_1}}','(bukti dukung)','{{BUKTI_DUKUNG}}'], 'Bukti dukung tidak dilampirkan.');
      if (!evidencePlaced) throw new Error('Placeholder dokumentasi pada template SUKET Gangguan Sistem tidak ditemukan. Pastikan template memiliki teks (dokumentasi 1) pada kolom Bukti Dukung.');
    } else {
      const selfiePlaced = insertSuketImageAtMarker_(body,r[22],['(dokumentasi 1)','{{DOKUMENTASI_1}}','(foto selfie)','{{FOTO_SELFIE}}'],'Dokumentasi swafoto tidak dilampirkan.');
      const activityPlaced = insertSuketImageAtMarker_(body,r[23],['(dokumentasi 2)','{{DOKUMENTASI_2}}','(foto kegiatan)','{{FOTO_KEGIATAN}}'],'Dokumentasi kegiatan tidak dilampirkan.');
      if (!selfiePlaced || !activityPlaced) throw new Error('Placeholder dokumentasi SUKET Turun Jaga tidak lengkap. Pastikan template memiliki (dokumentasi 1) dan (dokumentasi 2).');
    }
    // Sematkan gambar tanda tangan digital pelaksana pada blok nama pegawai,
    // sama seperti alur SUKET Kegiatan Kedinasan. Jangan menggantinya dengan teks.
    if(!r[24]) throw new Error('Berkas tanda tangan pelaksana tidak ditemukan pada pengajuan.');
    const signatureInserted = insertEmployeeSignature_(body, String(r[24]), employee.name);
    if(!signatureInserted) throw new Error('Tanda tangan pelaksana tidak dapat ditempatkan. Pastikan nama pegawai tercantum pada blok tanda tangan template SUKET Turun Jaga.');
    doc.saveAndClose();pdfFile=folders.pdfs.createFile(docCopy.getAs(MimeType.PDF).setName('SUKET_'+jenis+'_'+safe+'_'+stamp+'.pdf'));
    const now=new Date();
    // SUKET Turun Jaga mencatat pengambilan setelah disetujui dan PDF sukses terbit; tidak membutuhkan saldo TJ.
    if(jenis==='TURUN_JAGA'){
      const tj=getRekapTJSheet_();const recId='TJ-SUKET-'+String(id);const exists=tj.getLastRow()>1&&tj.getRange(2,1,tj.getLastRow()-1,1).getDisplayValues().flat().includes(recId);
      if(!exists)tj.appendRow([recId,employee.category,employee.key,employee.name,r[7],String(r[8]||'SUKET Turun Jaga'),'Riwayat pengambilan melalui '+id,'Sudah diambil',now,now,now]);
    }
    sh.getRange(rowNo,17).setValue('PDF terbit');sh.getRange(rowNo,18).setValue(docCopy.getId());sh.getRange(rowNo,19).setValue(pdfFile.getId());sh.getRange(rowNo,20).setValue(pdfFile.getUrl());sh.getRange(rowNo,22).setValue(now);
    return {success:true,pdfUrl:pdfFile.getUrl(),message:'SUKET disetujui dan PDF berhasil diterbitkan.'};
  }catch(err){if(pdfFile)try{pdfFile.setTrashed(true);}catch(e){}if(docCopy)try{docCopy.setTrashed(true);}catch(e){}throw err;}
  finally{lock.releaseLock();}
}


function updateStandaloneSuketStatusV2(password, id, newStatus, note) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const allowed = ['Menunggu Persetujuan', 'Perlu koreksi', 'Disetujui', 'Dibatalkan'];
  const status = String(newStatus || '').trim();
  if (allowed.indexOf(status) < 0) throw new Error('Status pengajuan tidak diperbolehkan.');
  const sh = getStandaloneSuketSheetV2_();
  if (sh.getLastRow() < 2) throw new Error('Pengajuan tidak ditemukan.');
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  const ix = ids.indexOf(String(id));
  if (ix < 0) throw new Error('Pengajuan tidak ditemukan.');
  const rowNo = ix + 2;
  const row = sh.getRange(rowNo, 1, 1, 26).getValues()[0];
  if (row[16] === 'PDF terbit' && status !== 'Disetujui') {
    throw new Error('PDF sudah terbit. Status tidak dapat dibatalkan melalui pengaturan biasa; hapus pengajuan jika memang perlu dikoreksi.');
  }
  if (row[16] === 'PDF terbit' && status === 'Disetujui') return {success:true, message:'Pengajuan ini sudah disetujui dan PDF telah terbit.'};
  row[16] = status;
  row[25] = String(note || '').trim();
  // Kolom TJ_RECORD_ID tetap kosong sampai PDF Turun Jaga berhasil diterbitkan.
  sh.getRange(rowNo, 1, 1, 26).setValues([row]);
  logTjAudit_('Ubah status pengajuan SUKET', id, status + (note ? ' | Catatan: ' + String(note).trim() : ''));
  return {success:true, message:'Status pengajuan diperbarui menjadi ' + status + '.'};
}

function deleteStandaloneSuketV2(password, id, reason) {
  if (!checkAdmin(password)) throw new Error('Password admin salah.');
  const why = String(reason || '').trim();
  if (!why) throw new Error('Alasan penghapusan wajib diisi.');
  const sh = getStandaloneSuketSheetV2_();
  if (sh.getLastRow() < 2) throw new Error('Pengajuan tidak ditemukan.');
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  const ix = ids.indexOf(String(id));
  if (ix < 0) throw new Error('Pengajuan tidak ditemukan.');
  const rowNo = ix + 2;
  const row = sh.getRange(rowNo, 1, 1, 25).getValues()[0];
  logTjAudit_('Hapus permanen pengajuan SUKET', id,
    String(row[3] || '') + ' | Jenis: ' + String(row[1] || '') + ' | Status: ' + String(row[16] || '') + ' | Alasan: ' + why);
  // Arsip foto, bukti, tanda tangan, Google Docs, dan PDF ikut dipindahkan ke Sampah.
  [row[13], row[22], row[23], row[24], row[17], row[18]].forEach(trashTjFileSafely_);
  // Hapus catatan riwayat Turun Jaga yang dibuat otomatis oleh SUKET ini, bila ada.
  if (String(row[1]) === 'TURUN_JAGA') {
    const tj = getRekapTJSheet_();
    if (tj.getLastRow() > 1) {
      const recId = 'TJ-SUKET-' + String(id);
      const recIds = tj.getRange(2, 1, tj.getLastRow() - 1, 1).getDisplayValues().flat();
      const recIx = recIds.indexOf(recId);
      if (recIx >= 0) tj.deleteRow(recIx + 2);
    }
  }
  sh.deleteRow(rowNo);
  return {success:true, message:'Pengajuan SUKET dan arsip terkait berhasil dihapus. Berkas Drive dipindahkan ke Sampah jika dapat diakses.'};
}

function getStandaloneSuketEditDataV2(id, employeeKey) {
  const sh = getStandaloneSuketSheetV2_();
  if (sh.getLastRow() < 2) throw new Error('Pengajuan tidak ditemukan.');
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  const ix = ids.indexOf(String(id));
  if (ix < 0) throw new Error('Pengajuan tidak ditemukan.');
  const r = sh.getRange(ix + 2, 1, 1, 26).getValues()[0];
  if (String(r[2]) !== String(employeeKey || '')) throw new Error('Nama pegawai tidak sesuai dengan pengajuan ini.');
  if (String(r[16]) !== 'Perlu koreksi') throw new Error('Pengajuan hanya dapat diedit jika berstatus Perlu koreksi.');
  return {success:true,id:String(r[0]),jenis:String(r[1]),employeeKey:String(r[2]),tanggal:r[7] instanceof Date?Utilities.formatDate(r[7],'Asia/Jakarta','yyyy-MM-dd'):String(r[7]||''),judul:String(r[8]||''),lokasi:String(r[9]||''),kesimpulan:String(r[10]||''),tindakLanjut:String(r[11]||''),kendala:String(r[12]||''),note:String(r[25]||'')};
}

function resubmitStandaloneSuketV2(data) {
  data = data || {};
  const id = String(data.id || '').trim();
  if (!id) throw new Error('ID pengajuan untuk diperbarui tidak ditemukan.');
  const jenis = String(data.jenis || '').toUpperCase();
  if (!['TURUN_JAGA','GANGGUAN_SISTEM'].includes(jenis)) throw new Error('Jenis SUKET tidak dikenali.');
  const tanggal = String(data.tanggal || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) throw new Error('Tanggal kegiatan wajib diisi.');
  const judul = String(data.judul || '').trim(), lokasi = String(data.lokasi || '').trim();
  const kesimpulan = String(data.kesimpulan || '').trim(), tindak = String(data.tindakLanjut || '').trim(), kendala = String(data.kendala || '').trim();
  if (jenis === 'TURUN_JAGA' && (!judul || !lokasi || !kesimpulan || !tindak)) throw new Error('Nama kegiatan, lokasi, kesimpulan, dan rencana tindak lanjut wajib diisi.');
  if (jenis === 'GANGGUAN_SISTEM' && !kendala) throw new Error('Kendala/permasalahan wajib diisi.');
  if (!String(data.signatureDataUrl || '')) throw new Error('Tanda tangan digital wajib dibubuhkan kembali saat mengajukan ulang.');
  if (data.consent !== true) throw new Error('Pernyataan kebenaran data wajib dicentang.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Sistem sedang memproses pengajuan lain. Coba kembali.');
  const newlyCreated = [];
  try {
    const sh = getStandaloneSuketSheetV2_();
    const ids = sh.getRange(2,1,Math.max(0,sh.getLastRow()-1),1).getDisplayValues().flat();
    const ix = ids.indexOf(id);
    if (ix < 0) throw new Error('Pengajuan tidak ditemukan.');
    const rowNo = ix + 2;
    const r = sh.getRange(rowNo,1,1,26).getValues()[0];
    if (String(r[1]) !== jenis) throw new Error('Jenis SUKET tidak sesuai dengan pengajuan awal.');
    if (String(r[2]) !== String(data.employeeKey || '')) throw new Error('Pegawai yang dipilih tidak sesuai dengan pemilik pengajuan.');
    if (String(r[16]) !== 'Perlu koreksi') throw new Error('Pengajuan sudah berubah status dan tidak dapat diajukan ulang.');
    const employee = getEmployeeDetails(String(r[2]));
    const folders = getTjFolders_();
    const oldEvidenceId=String(r[13]||''), oldSelfieId=String(r[22]||''), oldActivityPhotoId=String(r[23]||''), oldSignatureId=String(r[24]||'');
    let evidenceId = oldEvidenceId, selfieId = oldSelfieId, activityPhotoId = oldActivityPhotoId, signatureId = oldSignatureId;
    if (jenis === 'GANGGUAN_SISTEM' && data.buktiDataUrl) { evidenceId = saveImageDataUrl_(data.buktiDataUrl,folders.photos,'BUKTI_GANGGUAN_'+id+'_ULANG',false); newlyCreated.push(evidenceId); }
    if (jenis === 'TURUN_JAGA' && data.selfieDataUrl) { selfieId = saveImageDataUrl_(data.selfieDataUrl,folders.photos,'SELFIE_SUKET_'+id+'_ULANG',false); newlyCreated.push(selfieId); }
    if (jenis === 'TURUN_JAGA' && data.activityPhotoDataUrl) { activityPhotoId = saveImageDataUrl_(data.activityPhotoDataUrl,folders.photos,'FOTO_KEGIATAN_SUKET_'+id+'_ULANG',false); newlyCreated.push(activityPhotoId); }
    signatureId = saveImageDataUrl_(data.signatureDataUrl,folders.signatures,'TTD_SUKET_'+id+'_ULANG',true); newlyCreated.push(signatureId);
    const dateObj = new Date(tanggal+'T12:00:00');
    r[7]=dateObj; r[8]=judul; r[9]=lokasi; r[10]=kesimpulan; r[11]=tindak; r[12]=kendala;
    r[13]=evidenceId; r[14]=evidenceId?DriveApp.getFileById(evidenceId).getUrl():'';
    r[16]='Menunggu Persetujuan'; r[17]=''; r[18]=''; r[19]=''; r[21]='';
    r[22]=selfieId; r[23]=activityPhotoId; r[24]=signatureId;
    sh.getRange(rowNo,1,1,26).setValues([r]);
    // Setelah baris berhasil diperbarui, berkas lama yang diganti dipindahkan ke Sampah.
    [[oldEvidenceId,evidenceId],[oldSelfieId,selfieId],[oldActivityPhotoId,activityPhotoId],[oldSignatureId,signatureId]].forEach(function(pair){if(pair[0]&&pair[0]!==pair[1])trashTjFileSafely_(pair[0]);});
    logTjAudit_('Pengajuan ulang SUKET setelah koreksi',id,employee.name+' | '+jenis+' | Menunggu Persetujuan');
    return {success:true,id:id,message:'Perbaikan berhasil dikirim ulang. Pengajuan kembali masuk ke antrean pemeriksaan admin.'};
  } catch (err) {
    newlyCreated.forEach(function(fid){try{DriveApp.getFileById(fid).setTrashed(true);}catch(e){}});
    throw err;
  } finally { lock.releaseLock(); }
}

function getStandaloneSuketHistoryV2(){
  const sh=getStandaloneSuketSheetV2_(); if(sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,22).getValues().map(function(r){return {id:String(r[0]),jenis:String(r[1]),name:String(r[3]),tanggal:r[7] instanceof Date?Utilities.formatDate(r[7],'Asia/Jakarta','dd MMM yyyy'):String(r[7]||''),judul:String(r[8]||''),status:String(r[16]||''),pdfUrl:String(r[19]||''),dibuat:r[20] instanceof Date?Utilities.formatDate(r[20],'Asia/Jakarta','dd MMM yyyy HH:mm'):''};}).reverse().slice(0,40);
}

/** Bridge terbatas: hanya fungsi frontend yang sudah diizinkan. */
function dispatchClientCall(method,args) {
  const allowed = ["checkAdmin","getMenus","getAnnouncement","getLatestAgendas","getAllAgendas","saveAgenda","deleteAgenda","getAllMenus","saveMenu","deleteMenu","getAnnouncementAdmin","saveAnnouncement","getQuickAccessMenus","getAllQuickAccessMenus","saveQuickAccessMenu","deleteQuickAccessMenu","getPresensiActivitiesPublic","getPresensiActivitiesAdmin","submitTjActivityProposal","deletePresensiActivity","deleteTjAttendance","getTjStatsAdmin","getEmployeeOptions","getEmployeeDetails","submitPresensiTj","submitCombinedTjSuket","getPublicTjSubmissionList","getPublicTjSuketPdfData","checkMyTjSubmission","getMyTjSuketPdfData","getTjAttendanceAdmin","updateTjAttendanceStatus","generateSuketPdf","getRekapCutiRoster","getRekapCutiEmployeeDetail","getRekapCutiRecords","saveRekapCutiRecord","deleteRekapCutiRecord","getRekapCutiHolidayDates","getRekapCutiBalances","saveRekapCutiBalance","getRekapTJRoster","getRekapTJRecords","saveRekapTJRecord","setRekapTJStatus","deleteRekapTJRecord","submitStandaloneSuketV2","getStandaloneSuketAdminQueueV2","approveAndIssueStandaloneSuketV2","updateStandaloneSuketStatusV2","deleteStandaloneSuketV2","getStandaloneSuketEditDataV2","resubmitStandaloneSuketV2"];
  if (allowed.indexOf(String(method || '')) === -1) throw new Error('Pemanggilan fungsi tidak diizinkan.');
  const handler = globalThis[String(method)];
  if (typeof handler !== 'function') throw new Error('Fungsi backend tidak ditemukan: ' + method);
  return handler.apply(null,Array.isArray(args) ? args : []);
}
