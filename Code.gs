/**
 * GENERATOR JADWAL MINGGUAN PEGAWAI LENSA
 * Sumber: Google Spreadsheet Jadwal Pegawai Mingguan
 * Format data mengikuti struktur sheet yang diberikan.
 */
const CONFIG = {
  SPREADSHEET_ID: '169zLZ1rWRYKD3_HMOi-SJWlnnQMs8-0OtbQp-YXJFpc',
  HEADER_ROW: 5,
  UNIFORM_ROW: 6,
  HIJAB_ROW: 7,
  EMPLOYEE_START_ROW: 9,
  NAME_COLUMN: 2,
  FIRST_DAY_COLUMN: 3,
  DAY_COUNT: 7,
  TIMEZONE: 'Asia/Jakarta'
};
const MONTHS = [
  'Januari', 'Februari', 'Maret', 'April',
  'Mei', 'Juni', 'Juli', 'Agustus',
  'September', 'Oktober', 'November', 'Desember'
];


/**
 * Menyajikan halaman web saat dibuka langsung dan API JSONP untuk GitHub Pages.
 */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (params.action) {
    let result;
    try {
      if (params.action === 'months') result = getAvailableMonths();
      else if (params.action === 'weeks') result = getAvailableWeeks(params.month);
      else if (params.action === 'schedule') result = getSchedule(params.sheet);
      else if (params.action === 'test') result = testConnection();
      else result = { success: false, message: 'Aksi tidak dikenal.' };
    } catch (error) {
      result = { success: false, message: error && error.message ? error.message : String(error) };
    }
    return outputResponse(result, params.callback);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Jadwal Mingguan Pegawai LENSA')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Mengembalikan JSON atau JSONP untuk akses lintas domain. */
function outputResponse(data, callback) {
  const json = JSON.stringify(data);
  if (callback && /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Fungsi berikut dipanggil langsung dari Index.html melalui google.script.run:
 * getAvailableMonths(), getAvailableWeeks(month), getSchedule(sheetName).
 */

/**
 * Membuka spreadsheet sumber.
 */
/**
 * Membuka spreadsheet sumber.
 */
function getSourceSpreadsheet() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

/**
 * Memeriksa apakah sebuah sheet merupakan sheet jadwal mingguan.
 * Sheet pendukung akan otomatis diabaikan.
 */
function isWeeklyScheduleSheet(sheet) {
  const lastRow = sheet.getLastRow();

  if (lastRow < CONFIG.EMPLOYEE_START_ROW) return false;

  const title = String(sheet.getRange('A2').getDisplayValue()).trim();
  const nameHeader = String(sheet.getRange('B8').getDisplayValue())
    .trim()
    .toUpperCase();

  const dateValues = sheet
    .getRange(CONFIG.HEADER_ROW, CONFIG.FIRST_DAY_COLUMN, 1, CONFIG.DAY_COUNT)
    .getValues()[0];

  const validDateCount = dateValues.filter(isValidDate).length;

  return (
    title.toUpperCase().includes('JADWAL PEGAWAI') &&
    nameHeader === 'NAMA' &&
    validDateCount > 0
  );
}

/**
 * Memeriksa nilai tanggal.
 */
function isValidDate(value) {
  return value instanceof Date && !isNaN(value.getTime());
}

/**
 * Mengubah tanggal menjadi format ISO.
 */
function formatISODate(date) {
  return Utilities.formatDate(
    date,
    CONFIG.TIMEZONE,
    'yyyy-MM-dd'
  );
}

/**
 * Mengubah tanggal menjadi format Indonesia.
 */
function formatIndonesianDate(date) {
  return Utilities.formatDate(
    date,
    CONFIG.TIMEZONE,
    'dd MMMM yyyy'
  );
}

/**
 * Membaca metadata setiap sheet jadwal.
 */
function getScheduleMetadata(sheet) {
  const dateValues = sheet
    .getRange(CONFIG.HEADER_ROW, CONFIG.FIRST_DAY_COLUMN, 1, CONFIG.DAY_COUNT)
    .getValues()[0];

  const displayDates = sheet
    .getRange(CONFIG.HEADER_ROW, CONFIG.FIRST_DAY_COLUMN, 1, CONFIG.DAY_COUNT)
    .getDisplayValues()[0];

  const dates = [];

  dateValues.forEach((value, index) => {
    if (isValidDate(value)) {
      dates.push({
        date: formatISODate(value),
        label: displayDates[index],
        dayIndex: index,
        dayName: Utilities.formatDate(
          value,
          CONFIG.TIMEZONE,
          'EEEE'
        )
      });
    }
  });

  if (!dates.length) return null;

  const firstDate = new Date(dates[0].date + 'T00:00:00');
  const lastDate = new Date(dates[dates.length - 1].date + 'T00:00:00');

  return {
    sheetName: sheet.getName(),
    title: sheet.getRange('A2').getDisplayValue().trim(),
    period: sheet.getRange('A3').getDisplayValue().trim(),
    startDate: dates[0].date,
    endDate: dates[dates.length - 1].date,
    startLabel: formatIndonesianDate(firstDate),
    endLabel: formatIndonesianDate(lastDate),
    dates: dates
  };
}

/**
 * Mendapatkan seluruh sheet jadwal yang valid.
 */
function getWeeklySheets() {
  const spreadsheet = getSourceSpreadsheet();

  return spreadsheet.getSheets()
    .filter(isWeeklyScheduleSheet)
    .map(sheet => ({
      sheet: sheet,
      metadata: getScheduleMetadata(sheet)
    }))
    .filter(item => item.metadata !== null)
    .sort((a, b) =>
      a.metadata.startDate.localeCompare(b.metadata.startDate)
    );
}

/**
 * Daftar bulan yang tersedia.
 */
function getAvailableMonths() {
  const records = getWeeklySheets();
  const monthMap = {};

  records.forEach(item => {
    item.metadata.dates.forEach(day => {
      const date = new Date(day.date + 'T00:00:00');
      const monthNumber = date.getMonth() + 1;
      const year = date.getFullYear();
      const key = year + '-' + monthNumber;

      if (!monthMap[key]) {
        monthMap[key] = {
          month: monthNumber,
          year: year,
          label: MONTHS[monthNumber - 1] + ' ' + year
        };
      }
    });
  });

  const months = Object.values(monthMap).sort((a, b) =>
    a.year - b.year || a.month - b.month
  );

  return {
    success: true,
    months: months
  };
}

/**
 * Daftar minggu untuk bulan tertentu.
 * Periode lintas bulan tetap ditampilkan.
 */
function getAvailableWeeks(monthValue) {
  if (!monthValue || !/^\d{4}-\d{1,2}$/.test(String(monthValue))) {
    return {
      success: false,
      message: 'Parameter bulan harus berformat YYYY-M.'
    };
  }

  const parts = String(monthValue).split('-');
  const selectedYear = Number(parts[0]);
  const selectedMonth = Number(parts[1]);

  if (selectedMonth < 1 || selectedMonth > 12) {
    return {
      success: false,
      message: 'Bulan tidak valid.'
    };
  }

  const records = getWeeklySheets();

  const weeks = records
    .filter(item =>
      item.metadata.dates.some(day => {
        const date = new Date(day.date + 'T00:00:00');

        return (
          date.getFullYear() === selectedYear &&
          date.getMonth() + 1 === selectedMonth
        );
      })
    )
    .map(item => ({
      sheetName: item.metadata.sheetName,
      period: item.metadata.period,
      startDate: item.metadata.startDate,
      endDate: item.metadata.endDate,
      label:
        item.metadata.period ||
        item.metadata.startLabel + ' - ' + item.metadata.endLabel
    }));

  return {
    success: true,
    month: MONTHS[selectedMonth - 1] + ' ' + selectedYear,
    weeks: weeks
  };
}

/**
 * Membaca isi jadwal berdasarkan nama sheet.
 */
function getSchedule(sheetName) {
  if (!sheetName) {
    return {
      success: false,
      message: 'Nama sheet belum diberikan.'
    };
  }

  const spreadsheet = getSourceSpreadsheet();
  const sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet || !isWeeklyScheduleSheet(sheet)) {
    return {
      success: false,
      message: 'Sheet jadwal tidak ditemukan atau tidak valid.'
    };
  }

  const metadata = getScheduleMetadata(sheet);

  const uniform = sheet
    .getRange(CONFIG.UNIFORM_ROW, CONFIG.FIRST_DAY_COLUMN, 1, CONFIG.DAY_COUNT)
    .getDisplayValues()[0];

  const hijab = sheet
    .getRange(CONFIG.HIJAB_ROW, CONFIG.FIRST_DAY_COLUMN, 1, CONFIG.DAY_COUNT)
    .getDisplayValues()[0];

  const lastRow = sheet.getLastRow();
  const availableRows = Math.max(
    0,
    lastRow - CONFIG.EMPLOYEE_START_ROW + 1
  );

  const employeeRows = availableRows
    ? sheet.getRange(
        CONFIG.EMPLOYEE_START_ROW,
        1,
        availableRows,
        CONFIG.FIRST_DAY_COLUMN + CONFIG.DAY_COUNT - 1
      ).getDisplayValues()
    : [];

  const employees = [];

  employeeRows.forEach(row => {
    const number = String(row[0] || '').trim();
    const name = String(row[CONFIG.NAME_COLUMN - 1] || '').trim();

    // Berhenti ketika kolom nama kosong.
    if (!name) return;

    // Lewati baris judul atau catatan yang bukan nama pegawai.
    if (
      name.toUpperCase() === 'NAMA' ||
      name.toUpperCase().includes('JUMLAH')
    ) {
      return;
    }

    const assignments = [];

    for (let i = 0; i < CONFIG.DAY_COUNT; i++) {
      const dateInfo = metadata.dates.find(d => d.dayIndex === i);

      assignments.push({
        date: dateInfo ? dateInfo.date : null,
        day: dateInfo ? dateInfo.dayName : null,
        task: String(row[CONFIG.FIRST_DAY_COLUMN - 1 + i] || '').trim()
      });
    }

    employees.push({
      number: number,
      name: name,
      assignments: assignments
    });
  });

  const days = metadata.dates.map(day => ({
    date: day.date,
    label: day.label,
    dayName: day.dayName,
    uniform: String(uniform[day.dayIndex] || '').trim(),
    hijab: String(hijab[day.dayIndex] || '').trim(),
    employees: employees.map(employee => ({
      number: employee.number,
      name: employee.name,
      task: employee.assignments[day.dayIndex].task
    }))
  }));

  return {
    success: true,
    data: {
      sheetName: metadata.sheetName,
      title: metadata.title,
      period: metadata.period,
      startDate: metadata.startDate,
      endDate: metadata.endDate,
      employees: employees,
      days: days,
      totalEmployees: employees.length,
      updatedAt: Utilities.formatDate(
        new Date(),
        CONFIG.TIMEZONE,
        'dd MMMM yyyy HH:mm:ss'
      ) + ' WIB'
    }
  };
}

/**
 * Membaca seluruh jadwal.
 * Berguna untuk pemeriksaan dan pengujian.
 */
function getAllSchedules() {
  const records = getWeeklySheets();

  return {
    success: true,
    total: records.length,
    schedules: records.map(item => ({
      sheetName: item.metadata.sheetName,
      period: item.metadata.period,
      startDate: item.metadata.startDate,
      endDate: item.metadata.endDate
    }))
  };
}

/**
 * Tes koneksi dan struktur sumber data.
 */
function testConnection() {
  const spreadsheet = getSourceSpreadsheet();
  const records = getWeeklySheets();

  return {
    success: true,
    message: 'Koneksi spreadsheet berhasil.',
    spreadsheetName: spreadsheet.getName(),
    spreadsheetId: CONFIG.SPREADSHEET_ID,
    totalWeeklySheets: records.length,
    sheets: records.map(item => item.metadata.sheetName)
  };
}

