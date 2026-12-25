/**
 * ระบบลงเวลาและบริหารงานบุคคล (REST API Backend)
 * สำนักงานเขตพื้นที่การศึกษามัธยมศึกษาอุดรธานี (สพม.อุดรธานี)
 * กลุ่ม DLICT
 */

const TZ = 'Asia/Bangkok';
const SHEETS = {
  TEACHER: 'teacher',
  ATTENDANCE: 'attendance',
  LEAVES: 'leaves',
  TRIPS: 'official_trips',
  QUOTAS: 'leave_quotas',
  HOLIDAYS: 'holidays',
  SETTINGS: 'settings'
};

const HEADERS = {
  teacher: ['code', 'name', 'image', 'email', 'role', 'face_descriptors', 'photo_url', 'status', 'group'],
  attendance: ['id', 'date', 'time', 'timestamp', 'emp_code', 'name', 'type', 'method', 'status', 'lat', 'lng', 'note', 'recorded_by'],
  leaves: ['leave_id', 'emp_code', 'name', 'leave_type', 'start_date', 'end_date', 'total_days', 'reason', 'status', 'checker_email', 'checker_note', 'checker_date', 'director_email', 'director_note', 'director_date', 'created_at'],
  official_trips: ['trip_id', 'emp_code', 'name', 'title', 'location', 'start_date', 'end_date', 'doc_no', 'created_at'],
  leave_quotas: ['fiscal_year', 'leave_type', 'max_days_per_year', 'max_times_per_year'],
  holidays: ['date', 'holiday_name', 'is_working_day'],
  settings: ['key', 'value']
};

/**
 * สร้างโครงสร้างฐานข้อมูลทั้ง 7 ชีต และข้อมูลตั้งต้นอัตโนมัติ
 * กดปุ่ม Run ฟังก์ชันนี้ 1 ครั้งหลังวางโค้ด
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(HEADERS).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    const headers = HEADERS[sheetName];
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1e3a8a')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
  });

  // ตั้งค่าระบุรูปแบบ Text สำหรับคอลัมน์รหัสและวันที่ เพื่อกัน Google Sheets ตัดเลข 0 นำหน้า
  const teacherSheet = ss.getSheetByName(SHEETS.TEACHER);
  teacherSheet.getRange('A:A').setNumberFormat('@');
  const attSheet = ss.getSheetByName(SHEETS.ATTENDANCE);
  attSheet.getRange('B:C').setNumberFormat('@');
  attSheet.getRange('E:E').setNumberFormat('@');

  // Seed ค่า settings เริ่มต้นหากยังไม่มี
  const defaultSettings = {
    work_start_time: '08:30',
    work_end_time: '16:30',
    gps_mode: 'radius', // 'polygon' หรือ 'radius'
    office_lat: '17.396500',
    office_lng: '102.793200',
    gps_radius_meters: '200',
    office_geofence_polygon: '[]',
    qr_secret_token: 'SPMU-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    office_wifi_ips: '',
    logo_url: './logoสพมai.png'
  };
  const currentSettings = getSettingsMap();
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  Object.keys(defaultSettings).forEach(k => {
    if (currentSettings[k] === undefined) {
      settingsSheet.appendRow([k, defaultSettings[k]]);
    }
  });

  // Seed โควต้าการลาตามปีงบประมาณปัจจุบัน (พ.ศ.)
  const quotaSheet = ss.getSheetByName(SHEETS.QUOTAS);
  if (quotaSheet.getLastRow() <= 1) {
    const fy = getCurrentFiscalYearBE();
    const defaultQuotas = [
      [fy, 'ลาป่วย', 60, 0],
      [fy, 'ลากิจส่วนตัว', 45, 0],
      [fy, 'ลาพักผ่อน', 10, 0],
      [fy, 'ลาคลอดบุตร', 90, 1],
      [fy, 'ลาอุปสมบท', 120, 1],
      [fy, 'ลาไปช่วยภริยาที่คลอดบุตร', 15, 1]
    ];
    quotaSheet.getRange(2, 1, defaultQuotas.length, 4).setValues(defaultQuotas);
  }

  // Seed วันหยุดตัวอย่าง
  const holSheet = ss.getSheetByName(SHEETS.HOLIDAYS);
  if (holSheet.getLastRow() <= 1) {
    const y = new Date().getFullYear();
    const sampleHolidays = [
      [`${y}-01-01`, 'วันขึ้นปีใหม่', 'NO'],
      [`${y}-04-06`, 'วันจักรี', 'NO'],
      [`${y}-04-13`, 'วันสงกรานต์', 'NO'],
      [`${y}-04-14`, 'วันสงกรานต์', 'NO'],
      [`${y}-04-15`, 'วันสงกรานต์', 'NO'],
      [`${y}-05-04`, 'วันฉัตรมงคล', 'NO'],
      [`${y}-06-03`, 'วันเฉลิมพระชนมพรรษาพระราชินี', 'NO'],
      [`${y}-07-28`, 'วันเฉลิมพระชนมพรรษาพระบาทสมเด็จพระเจ้าอยู่หัว', 'NO'],
      [`${y}-08-12`, 'วันแม่แห่งชาติ', 'NO'],
      [`${y}-10-13`, 'วันนวมินทรมหาราช', 'NO'],
      [`${y}-10-23`, 'วันปิยมหาราช', 'NO'],
      [`${y}-12-05`, 'วันพ่อแห่งชาติ', 'NO'],
      [`${y}-12-10`, 'วันรัฐธรรมนูญ', 'NO'],
      [`${y}-12-31`, 'วันสิ้นปี', 'NO']
    ];
    holSheet.getRange(2, 1, sampleHolidays.length, 3).setNumberFormat('@').setValues(sampleHolidays);
  }

  // Seed บัญชี Admin เริ่มต้น (กรณีชีต teacher ว่างเปล่า)
  if (teacherSheet.getLastRow() <= 1) {
    teacherSheet.appendRow([
      "'ADMIN001",
      'ผู้ดูแลระบบ (DLICT)',
      'นักวิชาการคอมพิวเตอร์',
      'admin@spmu.go.th',
      'admin',
      '[]',
      '',
      'active',
      'กลุ่ม DLICT'
    ]);
  }

  return { success: true, message: 'สร้างโครงสร้างฐานข้อมูล สพม.อุดรธานี ทั้ง 7 ชีตเรียบร้อยแล้ว' };
}

/* ==================== HTTP ROUTER (CORS SAFE) ==================== */

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = params.action || 'ping';
  try {
    const result = routeAction(action, params);
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ success: false, message: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    let data = {};
    if (e && e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    }
    const action = data.action || ((e && e.parameter) ? e.parameter.action : '');
    const result = routeAction(action, data);
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ success: false, message: err.message || String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function routeAction(action, payload) {
  switch (action) {
    case 'ping':
      return { success: true, service: 'SPMU HR & Attendance API', timestamp: nowTimestamp() };
    case 'login':
      return apiLogin(payload);
    case 'getPublicConfig':
      return apiGetPublicConfig();
    case 'getSettings':
      return apiGetSettings();
    case 'saveSettings':
      return withLock(() => apiSaveSettings(payload));
    case 'getUsers':
      return apiGetUsers(payload);
    case 'saveUser':
      return withLock(() => apiSaveUser(payload));
    case 'deleteUser':
      return withLock(() => apiDeleteUser(payload));
    case 'importUsers':
      return withLock(() => apiImportUsers(payload));
    case 'saveFace':
      return withLock(() => apiSaveFace(payload));
    case 'recordAttendance':
      return withLock(() => apiRecordAttendance(payload));
    case 'recordFaceAttendance':
      return withLock(() => apiRecordFaceAttendance(payload));
    case 'manualAttendance':
      return withLock(() => apiManualAttendance(payload));
    case 'getAttendance':
      return apiGetAttendance(payload);
    case 'getDashboardStats':
      return apiGetDashboardStats(payload);
    case 'getLeaveQuotas':
      return apiGetLeaveQuotas(payload);
    case 'saveLeaveQuota':
      return withLock(() => apiSaveLeaveQuota(payload));
    case 'getLeaveBalance':
      return apiGetLeaveBalance(payload);
    case 'getLeaves':
      return apiGetLeaves(payload);
    case 'submitLeave':
      return withLock(() => apiSubmitLeave(payload));
    case 'approveLeave':
      return withLock(() => apiApproveLeave(payload));
    case 'getTrips':
      return apiGetTrips(payload);
    case 'submitTrip':
      return withLock(() => apiSubmitTrip(payload));
    case 'deleteTrip':
      return withLock(() => apiDeleteTrip(payload));
    case 'getHolidays':
      return apiGetHolidays();
    case 'saveHoliday':
      return withLock(() => apiSaveHoliday(payload));
    case 'deleteHoliday':
      return withLock(() => apiDeleteHoliday(payload));
    case 'getReports':
      return apiGetReports(payload);
    default:
      return { success: false, message: 'ไม่พบ API Endpoint: ' + action };
  }
}

/* ==================== HELPER UTILITIES ==================== */

function withLock(fn) {
  const lock = LockService.getScriptLock();
  const acquired = lock.tryLock(25000);
  if (!acquired) {
    return { success: false, message: 'ระบบกำลังประมวลผลคำขออื่น กรุณาลองใหม่อีกครั้ง' };
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    setupDatabase();
    sh = ss.getSheetByName(name);
  }
  return sh;
}

function sheetToObjects(sheetName) {
  const sh = getSheet(sheetName);
  const values = sh.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0].map(h => String(h).trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r.every(c => c === '' || c === null || c === undefined)) continue;
    const obj = { _rowIndex: i + 1 };
    for (let c = 0; c < headers.length; c++) {
      obj[headers[c]] = r[c];
    }
    rows.push(obj);
  }
  return rows;
}

function normalizeDate(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ, 'yyyy-MM-dd');
  }
  const s = String(val).trim().replace(/^'/, '');
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    let yr = parseInt(m[3], 10);
    if (yr > 2400) yr -= 543;
    return `${yr}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  return s;
}

function normalizeTime(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ, 'HH:mm:ss');
  }
  const s = String(val).trim().replace(/^'/, '');
  if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) {
    const p = s.split(':');
    return `${p[0].padStart(2, '0')}:${p[1].padStart(2, '0')}:${(p[2] || '00').padStart(2, '0')}`;
  }
  return s;
}

function normalizeCode(val) {
  return String(val === undefined || val === null ? '' : val).trim().replace(/^'/, '');
}

function asTextCell(val) {
  const s = String(val === undefined || val === null ? '' : val).trim();
  return s ? "'" + s : '';
}

function nowDate() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function nowTime() {
  return Utilities.formatDate(new Date(), TZ, 'HH:mm:ss');
}

function nowTimestamp() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function getCurrentFiscalYearBE(dateStr) {
  const dStr = dateStr ? normalizeDate(dateStr) : nowDate();
  const [y, m] = dStr.split('-').map(Number);
  return (m >= 10) ? (y + 543 + 1) : (y + 543);
}

function getFiscalYearDateRange(fyBE) {
  const endCE = Number(fyBE) - 543;
  return { start: `${endCE - 1}-10-01`, end: `${endCE}-09-30` };
}

function timeToMinutes(tStr) {
  const t = normalizeTime(tStr);
  const parts = t.split(':').map(Number);
  return (parts[0] || 0) * 60 + (parts[1] || 0);
}

function parseJsonSafe(str, fallback) {
  try {
    if (!str) return fallback;
    if (typeof str === 'object') return str;
    return JSON.parse(str);
  } catch (e) {
    return fallback;
  }
}

function getSettingsMap() {
  const rows = sheetToObjects(SHEETS.SETTINGS);
  const map = {};
  rows.forEach(r => {
    if (r.key) map[String(r.key).trim()] = r.value !== undefined ? String(r.value) : '';
  });
  return map;
}

/* ==================== GEOFENCING (SERVER VERIFICATION) ==================== */

function haversineDistance(lat1, lng1, lat2, lng2) {
  const R = 6371000;
  const toRad = d => d * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLng = toRad(lng2 - lng1);
  const a = Math.sin(dLat / 2) ** 2 +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
            Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function isPointInPolygon(lat, lng, polygon) {
  let inside = false;
  for (let i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
    const yi = Number(polygon[i][0]), xi = Number(polygon[i][1]);
    const yj = Number(polygon[j][0]), xj = Number(polygon[j][1]);
    const intersect = ((yi > lat) !== (yj > lat)) &&
      (lng < (xj - xi) * (lat - yi) / ((yj - yi) || 1e-12) + xi);
    if (intersect) inside = !inside;
  }
  return inside;
}

function distancePointToSegmentMeters(lat, lng, lat1, lng1, lat2, lng2) {
  const cosLat = Math.cos(lat * Math.PI / 180);
  const metersPerDegLat = 111320;
  const metersPerDegLng = 111320 * cosLat;
  const px = 0, py = 0;
  const ax = (lng1 - lng) * metersPerDegLng;
  const ay = (lat1 - lat) * metersPerDegLat;
  const bx = (lng2 - lng) * metersPerDegLng;
  const by = (lat2 - lat) * metersPerDegLat;
  const dx = bx - ax, dy = by - ay;
  const lenSq = dx * dx + dy * dy;
  let t = lenSq === 0 ? 0 : ((px - ax) * dx + (py - ay) * dy) / lenSq;
  t = Math.max(0, Math.min(1, t));
  const cx = ax + t * dx, cy = ay + t * dy;
  return Math.sqrt(cx * cx + cy * cy);
}

function verifyGeofence(lat, lng, settings) {
  const mode = (settings.gps_mode || 'radius').toLowerCase();
  const nLat = parseFloat(lat);
  const nLng = parseFloat(lng);

  if (isNaN(nLat) || isNaN(nLng)) {
    return { inside: false, distance: null, mode, message: 'ไม่พบพิกัด GPS กรุณาเปิดสิทธิ์ตำแหน่งที่ตั้ง' };
  }

  if (mode === 'polygon') {
    const polygon = parseJsonSafe(settings.office_geofence_polygon, []);
    if (Array.isArray(polygon) && polygon.length >= 3) {
      if (isPointInPolygon(nLat, nLng, polygon)) {
        return { inside: true, distance: 0, mode: 'polygon', message: 'อยู่ในพื้นที่ สพม.อุดรธานี' };
      }
      let minDist = Infinity;
      for (let i = 0; i < polygon.length; i++) {
        const j = (i + 1) % polygon.length;
        const d = distancePointToSegmentMeters(
          nLat, nLng,
          Number(polygon[i][0]), Number(polygon[i][1]),
          Number(polygon[j][0]), Number(polygon[j][1])
        );
        if (d < minDist) minDist = d;
      }
      const dist = Math.round(minDist);
      return {
        inside: false,
        distance: dist,
        mode: 'polygon',
        message: `อยู่นอกพื้นที่ สพม.อุดรธานี (ห่างจากขอบเขต ${dist} เมตร)`
      };
    }
  }

  // Fallback / Radius Mode
  const officeLat = parseFloat(settings.office_lat || '17.3965');
  const officeLng = parseFloat(settings.office_lng || '102.7932');
  const radius = parseFloat(settings.gps_radius_meters || '200');
  const totalDist = haversineDistance(nLat, nLng, officeLat, officeLng);
  const outsideDist = Math.max(0, Math.round(totalDist - radius));

  if (totalDist <= radius) {
    return {
      inside: true,
      distance: Math.round(totalDist),
      mode: 'radius',
      message: `อยู่ในพื้นที่ สพม.อุดรธานี (ห่างจุดศูนย์กลาง ${Math.round(totalDist)} ม.)`
    };
  }
  return {
    inside: false,
    distance: outsideDist,
    mode: 'radius',
    message: `อยู่นอกพื้นที่ สพม.อุดรธานี (ห่างจากขอบเขต ${outsideDist} เมตร)`
  };
}

/* ==================== AUTH & SETTINGS ==================== */

function apiLogin(payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  if (!email) return { success: false, message: 'กรุณาระบุอีเมล' };

  const users = sheetToObjects(SHEETS.TEACHER);
  const found = users.find(u => String(u.email || '').trim().toLowerCase() === email);
  if (!found) {
    return { success: false, message: 'ไม่พบอีเมลนี้ในระบบ กรุณาติดต่อกลุ่ม DLICT' };
  }
  if (String(found.status || 'active').toLowerCase() === 'inactive') {
    return { success: false, message: 'บัญชีนี้ถูกระงับการใช้งาน' };
  }

  const pendingCount = countPendingLeavesForRole(String(found.role || 'staff').toLowerCase());
  const desc = parseJsonSafe(found.face_descriptors, []);

  return {
    success: true,
    user: {
      code: normalizeCode(found.code),
      name: String(found.name || '').trim(),
      image: String(found.image || '').trim(),
      email: String(found.email || '').trim().toLowerCase(),
      role: String(found.role || 'staff').trim().toLowerCase(),
      group: String(found.group || '').trim(),
      photo_url: String(found.photo_url || '').trim(),
      status: String(found.status || 'active').trim(),
      has_face: Array.isArray(desc) && desc.length > 0
    },
    pendingLeaves: pendingCount
  };
}

function countPendingLeavesForRole(role) {
  const leaves = sheetToObjects(SHEETS.LEAVES);
  if (role === 'checker') return leaves.filter(l => l.status === 'รอตรวจสอบ').length;
  if (role === 'director') return leaves.filter(l => l.status === 'รอผู้อำนวยการอนุมัติ').length;
  if (role === 'admin') return leaves.filter(l => l.status === 'รอตรวจสอบ' || l.status === 'รอผู้อำนวยการอนุมัติ').length;
  return 0;
}

function apiGetPublicConfig() {
  const s = getSettingsMap();
  return {
    success: true,
    settings: {
      work_start_time: s.work_start_time || '08:30',
      work_end_time: s.work_end_time || '16:30',
      gps_mode: s.gps_mode || 'radius',
      office_lat: parseFloat(s.office_lat || '17.3965'),
      office_lng: parseFloat(s.office_lng || '102.7932'),
      gps_radius_meters: parseFloat(s.gps_radius_meters || '200'),
      office_geofence_polygon: parseJsonSafe(s.office_geofence_polygon, []),
      logo_url: s.logo_url || ''
    }
  };
}

function apiGetSettings() {
  const s = getSettingsMap();
  return {
    success: true,
    settings: {
      work_start_time: s.work_start_time || '08:30',
      work_end_time: s.work_end_time || '16:30',
      gps_mode: s.gps_mode || 'radius',
      office_lat: parseFloat(s.office_lat || '17.3965'),
      office_lng: parseFloat(s.office_lng || '102.7932'),
      gps_radius_meters: parseFloat(s.gps_radius_meters || '200'),
      office_geofence_polygon: parseJsonSafe(s.office_geofence_polygon, []),
      qr_secret_token: s.qr_secret_token || '',
      office_wifi_ips: s.office_wifi_ips || '',
      logo_url: s.logo_url || ''
    }
  };
}

function apiSaveSettings(payload) {
  const updates = payload.settings || payload;
  const allowedKeys = [
    'work_start_time', 'work_end_time', 'gps_mode',
    'office_lat', 'office_lng', 'gps_radius_meters',
    'office_geofence_polygon', 'qr_secret_token', 'office_wifi_ips',
    'logo_url'
  ];
  const sh = getSheet(SHEETS.SETTINGS);
  const rows = sh.getDataRange().getValues();
  const rowIndexMap = {};
  for (let i = 1; i < rows.length; i++) {
    rowIndexMap[String(rows[i][0]).trim()] = i + 1;
  }

  allowedKeys.forEach(k => {
    if (updates[k] === undefined) return;
    let val = updates[k];
    if (k === 'office_geofence_polygon' && typeof val !== 'string') {
      val = JSON.stringify(val);
    }
    const strVal = String(val);
    if (rowIndexMap[k]) {
      sh.getRange(rowIndexMap[k], 2).setNumberFormat('@').setValue(strVal);
    } else {
      sh.appendRow([k, strVal]);
    }
  });

  return { success: true, message: 'บันทึกการตั้งค่าระบบเรียบร้อยแล้ว' };
}

/* ==================== USERS & FACE DATA ==================== */

function apiGetUsers(payload) {
  const includeDescriptors = String(payload.includeDescriptors || '') === 'true' || payload.includeDescriptors === true;
  const rows = sheetToObjects(SHEETS.TEACHER);
  const users = rows.map(r => {
    const desc = parseJsonSafe(r.face_descriptors, []);
    const item = {
      code: normalizeCode(r.code),
      name: String(r.name || '').trim(),
      image: String(r.image || '').trim(),
      email: String(r.email || '').trim().toLowerCase(),
      role: String(r.role || 'staff').trim().toLowerCase(),
      photo_url: String(r.photo_url || '').trim(),
      status: String(r.status || 'active').trim(),
      group: String(r.group || '').trim(),
      has_face: Array.isArray(desc) && desc.length > 0,
      face_count: Array.isArray(desc) ? desc.length : 0
    };
    if (includeDescriptors) {
      item.face_descriptors = Array.isArray(desc) ? desc : [];
    }
    return item;
  });
  return { success: true, users };
}

function apiSaveUser(payload) {
  const u = payload.user || payload;
  const code = normalizeCode(u.code);
  const name = String(u.name || '').trim();
  const email = String(u.email || '').trim().toLowerCase();
  if (!code || !name || !email) {
    return { success: false, message: 'กรุณาระบุรหัสบุคลากร ชื่อ-สกุล และอีเมล' };
  }

  const sh = getSheet(SHEETS.TEACHER);
  const rows = sheetToObjects(SHEETS.TEACHER);
  const originalCode = normalizeCode(u.original_code || code);
  const existing = rows.find(r => normalizeCode(r.code) === originalCode);

  if (existing) {
    const rowIdx = existing._rowIndex;
    sh.getRange(rowIdx, 1, 1, 9).setValues([[
      asTextCell(code),
      name,
      String(u.image || existing.image || '').trim(),
      email,
      String(u.role || existing.role || 'staff').trim().toLowerCase(),
      existing.face_descriptors || '[]',
      String(u.photo_url !== undefined ? u.photo_url : (existing.photo_url || '')).trim(),
      String(u.status || existing.status || 'active').trim(),
      String(u.group !== undefined ? u.group : (existing.group || '')).trim()
    ]]);
    return { success: true, message: 'แก้ไขข้อมูลบุคลากรเรียบร้อยแล้ว' };
  } else {
    if (rows.some(r => normalizeCode(r.code) === code)) {
      return { success: false, message: 'รหัสบุคลากรนี้มีอยู่ในระบบแล้ว' };
    }
    sh.appendRow([
      asTextCell(code),
      name,
      String(u.image || '').trim(),
      email,
      String(u.role || 'staff').trim().toLowerCase(),
      '[]',
      String(u.photo_url || '').trim(),
      String(u.status || 'active').trim(),
      String(u.group || '').trim()
    ]);
    return { success: true, message: 'เพิ่มบุคลากรเรียบร้อยแล้ว' };
  }
}

function apiDeleteUser(payload) {
  const code = normalizeCode(payload.code);
  if (!code) return { success: false, message: 'ไม่พบรหัสบุคลากร' };
  const sh = getSheet(SHEETS.TEACHER);
  const rows = sheetToObjects(SHEETS.TEACHER);
  const target = rows.find(r => normalizeCode(r.code) === code);
  if (!target) return { success: false, message: 'ไม่พบบุคลากรที่ต้องการลบ' };
  sh.deleteRow(target._rowIndex);
  return { success: true, message: 'ลบบุคลากรเรียบร้อยแล้ว' };
}

function apiImportUsers(payload) {
  const items = payload.users || [];
  if (!Array.isArray(items) || items.length === 0) {
    return { success: false, message: 'ไม่พบข้อมูลบุคลากรที่จะนำเข้า' };
  }

  const sh = getSheet(SHEETS.TEACHER);
  const existingRows = sheetToObjects(SHEETS.TEACHER);
  const byCode = {};
  existingRows.forEach(r => { byCode[normalizeCode(r.code)] = r; });

  let added = 0;
  let updated = 0;
  const toAppend = [];

  items.forEach(item => {
    const code = normalizeCode(item.code);
    const name = String(item.name || '').trim();
    const email = String(item.email || '').trim().toLowerCase();
    if (!code || !name) return;

    const existing = byCode[code];
    if (existing) {
      sh.getRange(existing._rowIndex, 1, 1, 5).setValues([[
        asTextCell(code),
        name,
        String(item.image || existing.image || '').trim(),
        email || String(existing.email || '').trim().toLowerCase(),
        String(item.role || existing.role || 'staff').trim().toLowerCase()
      ]]);
      if (item.group !== undefined && item.group !== '') {
        sh.getRange(existing._rowIndex, 9).setValue(String(item.group).trim());
      }
      updated++;
    } else {
      toAppend.push([
        asTextCell(code),
        name,
        String(item.image || '').trim(),
        email,
        String(item.role || 'staff').trim().toLowerCase(),
        '[]',
        String(item.photo_url || '').trim(),
        String(item.status || 'active').trim(),
        String(item.group || '').trim()
      ]);
      added++;
    }
  });

  if (toAppend.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, 9).setValues(toAppend);
  }

  return {
    success: true,
    added,
    updated,
    message: `นำเข้าเรียบร้อย: เพิ่มใหม่ ${added} รายการ, อัปเดต ${updated} รายการ`
  };
}

function apiSaveFace(payload) {
  const code = normalizeCode(payload.emp_code || payload.code);
  const descriptors = payload.descriptors || payload.face_descriptors;
  if (!code) return { success: false, message: 'กรุณาเลือกบุคลากร' };
  const actorCode = normalizeCode(payload.actor_code);
  const actorRole = String(payload.actor_role || '').toLowerCase();
  if (actorRole !== 'admin' && actorCode && actorCode !== code) {
    return { success: false, message: 'คุณลงทะเบียนใบหน้าได้เฉพาะบัญชีของตนเองเท่านั้น' };
  }
  if (!Array.isArray(descriptors) || descriptors.length === 0) {
    return { success: false, message: 'ไม่พบข้อมูล Face Descriptor' };
  }

  const sh = getSheet(SHEETS.TEACHER);
  const rows = sheetToObjects(SHEETS.TEACHER);
  const target = rows.find(r => normalizeCode(r.code) === code);
  if (!target) return { success: false, message: `ไม่พบรหัสบุคลากร ${code}` };

  // บีบอัดทศนิยมเหลือ 5 ตำแหน่งเพื่อประหยัดพื้นที่เซลล์ใน Google Sheets (ขีดจำกัด 50,000 ตัวอักษร/เซลล์)
  const compact = descriptors.map(d =>
    Array.from(d).map(n => Number(Number(n).toFixed(5)))
  );

  sh.getRange(target._rowIndex, 6).setValue(JSON.stringify(compact));
  if (payload.photo_url) {
    sh.getRange(target._rowIndex, 7).setValue(String(payload.photo_url));
  }

  return {
    success: true,
    count: compact.length,
    message: `บันทึกข้อมูลใบหน้า (${compact.length} ท่า) ของ ${target.name} สำเร็จ`
  };
}

/* ==================== ATTENDANCE ==================== */

function apiRecordFaceAttendance(payload) {
  const descriptor = payload.face_descriptor;
  const type = String(payload.type || '').trim();
  if (!Array.isArray(descriptor) || descriptor.length !== 128 ||
      descriptor.some(value => !Number.isFinite(Number(value)))) {
    return { success: false, message: 'ข้อมูลใบหน้าไม่ถูกต้อง กรุณาลองสแกนอีกครั้ง' };
  }
  if (type !== 'เข้า' && type !== 'ออก') {
    return { success: false, message: 'ประเภทการลงเวลาไม่ถูกต้อง' };
  }
  if (payload.lat === undefined || payload.lat === null || payload.lng === undefined || payload.lng === null) {
    return { success: false, message: 'กรุณาอนุญาตการเข้าถึงตำแหน่งที่ตั้งก่อนลงเวลา' };
  }

  const threshold = 0.48;
  const matches = [];
  sheetToObjects(SHEETS.TEACHER).forEach(user => {
    if (String(user.status || 'active').toLowerCase() === 'inactive') return;
    const descriptors = parseJsonSafe(user.face_descriptors, []);
    if (!Array.isArray(descriptors)) return;

    let bestDistance = Infinity;
    descriptors.forEach(saved => {
      if (!Array.isArray(saved) || saved.length !== 128) return;
      let sum = 0;
      for (let i = 0; i < 128; i++) {
        const delta = Number(descriptor[i]) - Number(saved[i]);
        sum += delta * delta;
      }
      bestDistance = Math.min(bestDistance, Math.sqrt(sum));
    });
    if (Number.isFinite(bestDistance)) matches.push({ user, distance: bestDistance });
  });

  matches.sort((a, b) => a.distance - b.distance);
  if (!matches.length || matches[0].distance > threshold) {
    return { success: false, message: 'ไม่พบใบหน้าที่ลงทะเบียนไว้ กรุณาลองใหม่หรือติดต่อผู้ดูแลระบบ' };
  }
  if (matches.length > 1 && matches[1].distance - matches[0].distance < 0.03) {
    return { success: false, message: 'ผลการยืนยันใบหน้าไม่ชัดเจน กรุณาลองใหม่ในที่มีแสงสว่างเพียงพอ' };
  }

  return apiRecordAttendance({
    emp_code: normalizeCode(matches[0].user.code),
    type,
    method: 'FACE',
    lat: payload.lat,
    lng: payload.lng,
    note: 'สแกนใบหน้าผ่านโหมด Kiosk'
  });
}

function apiRecordAttendance(payload) {
  const empCode = normalizeCode(payload.emp_code);
  const type = String(payload.type || 'เข้า').trim();
  const method = String(payload.method || 'GPS').trim().toUpperCase();
  const lat = payload.lat !== undefined && payload.lat !== null ? payload.lat : '';
  const lng = payload.lng !== undefined && payload.lng !== null ? payload.lng : '';
  const note = String(payload.note || '').trim();
  const recordedBy = String(payload.recorded_by || empCode).trim();

  if (!empCode) return { success: false, message: 'กรุณาระบุรหัสบุคลากร' };
  if (!['เข้า', 'ออก'].includes(type)) return { success: false, message: 'ประเภทการลงเวลาไม่ถูกต้อง' };

  const users = sheetToObjects(SHEETS.TEACHER);
  const user = users.find(u => normalizeCode(u.code) === empCode);
  if (!user) return { success: false, message: `ไม่พบรหัสบุคลากร ${empCode}` };

  const settings = getSettingsMap();

  // 1. ตรวจสอบ QR Token
  if (method === 'QR') {
    const token = String(payload.qr_token || '').trim();
    const validToken = String(settings.qr_secret_token || '').trim();
    if (!validToken || token !== validToken) {
      return { success: false, message: 'QR Code ไม่ถูกต้องหรือหมดอายุ กรุณาสแกนจากจุดลงเวลาของ สพม.อุดรธานี' };
    }
  }

  // 2. ตรวจสอบ Geofence สำหรับ GPS และ FACE (ถ้ามีการส่งพิกัดมา หรือบังคับใน GPS)
  if (method === 'GPS' || (method === 'FACE' && lat !== '' && lng !== '')) {
    const geo = verifyGeofence(lat, lng, settings);
    if (!geo.inside) {
      return { success: false, geofence: geo, message: geo.message };
    }
  }

  const today = method === 'MANUAL' && payload.date ? normalizeDate(payload.date) : nowDate();
  const currentTime = method === 'MANUAL' && payload.time ? normalizeTime(payload.time) : nowTime();
  const ts = `${today} ${currentTime}`;

  // 3. จำกัดการลงเวลาแต่ละประเภทให้ทำได้ครั้งเดียวต่อวัน
  const sh = getSheet(SHEETS.ATTENDANCE);
  const attRows = sheetToObjects(SHEETS.ATTENDANCE);
  const dup = attRows.find(r =>
    normalizeDate(r.date) === today &&
    normalizeCode(r.emp_code) === empCode &&
    String(r.type || '').trim() === type
  );
  if (dup) {
    return {
      success: false,
      duplicate: true,
      record: {
        emp_code: empCode,
        name: user.name,
        type,
        date: today,
        time: normalizeTime(dup.time),
        status: dup.status,
        method: dup.method
      },
      message: `${user.name} ลงเวลา${type}วันนี้ไปแล้วเมื่อ ${normalizeTime(dup.time).slice(0, 5)} น.`
    };
  }

  // 4. คำนวณสถานะ ปกติ / มาสาย
  let status = payload.status || 'ปกติ';
  if (!payload.status && type === 'เข้า') {
    const startLimit = timeToMinutes(settings.work_start_time || '08:30');
    const actualMin = timeToMinutes(currentTime);
    status = actualMin > startLimit ? 'มาสาย' : 'ปกติ';
  }

  const id = 'AT' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
  sh.appendRow([
    id,
    asTextCell(today),
    asTextCell(currentTime),
    asTextCell(ts),
    asTextCell(empCode),
    String(user.name),
    type,
    method,
    status,
    lat,
    lng,
    note,
    recordedBy
  ]);

  return {
    success: true,
    record: { id, date: today, time: currentTime, emp_code: empCode, name: user.name, type, method, status },
    message: `บันทึกเวลา${type}สำเร็จ: ${user.name} (${currentTime.slice(0, 5)} น. - ${status})`
  };
}

function apiManualAttendance(payload) {
  const empCode = normalizeCode(payload.emp_code);
  const date = normalizeDate(payload.date || nowDate());
  const time = normalizeTime(payload.time || '08:30:00');
  const type = String(payload.type || 'เข้า').trim();
  const status = String(payload.status || 'ปกติ').trim();
  const note = String(payload.note || 'บันทึก/แก้ไขโดยผู้ดูแลระบบ').trim();
  const recordedBy = String(payload.recorded_by || 'admin').trim();

  if (!empCode) return { success: false, message: 'ไม่พบรหัสบุคลากร' };

  const sh = getSheet(SHEETS.ATTENDANCE);
  const rows = sheetToObjects(SHEETS.ATTENDANCE);
  const existing = rows.find(r =>
    normalizeDate(r.date) === date &&
    normalizeCode(r.emp_code) === empCode &&
    String(r.type) === type
  );

  if (existing && payload.id !== 'NEW') {
    sh.getRange(existing._rowIndex, 3).setNumberFormat('@').setValue(time);
    sh.getRange(existing._rowIndex, 4).setNumberFormat('@').setValue(`${date} ${time}`);
    sh.getRange(existing._rowIndex, 8).setValue('MANUAL');
    sh.getRange(existing._rowIndex, 9).setValue(status);
    sh.getRange(existing._rowIndex, 12).setValue(note);
    sh.getRange(existing._rowIndex, 13).setValue(recordedBy);
    return { success: true, message: 'แก้ไขเวลาลงทะเบียนเรียบร้อยแล้ว' };
  }

  return apiRecordAttendance({
    emp_code: empCode, date, time, type, method: 'MANUAL', status, note, recorded_by: recordedBy
  });
}

function apiGetAttendance(payload) {
  const filterDate = payload.date ? normalizeDate(payload.date) : '';
  const filterEmp = payload.emp_code ? normalizeCode(payload.emp_code) : '';
  const rows = sheetToObjects(SHEETS.ATTENDANCE);
  const records = rows.filter(r => {
    if (filterDate && normalizeDate(r.date) !== filterDate) return false;
    if (filterEmp && normalizeCode(r.emp_code) !== filterEmp) return false;
    return true;
  }).map(r => ({
    id: r.id,
    date: normalizeDate(r.date),
    time: normalizeTime(r.time),
    timestamp: r.timestamp,
    emp_code: normalizeCode(r.emp_code),
    name: r.name,
    type: r.type,
    method: r.method,
    status: r.status,
    lat: r.lat,
    lng: r.lng,
    note: r.note,
    recorded_by: r.recorded_by
  })).reverse();
  return { success: true, records };
}

function apiGetDashboardStats(payload) {
  const dateStr = payload.date ? normalizeDate(payload.date) : nowDate();
  const empCode = payload.emp_code ? normalizeCode(payload.emp_code) : '';
  const caller = empCode
    ? sheetToObjects(SHEETS.TEACHER).find(u => normalizeCode(u.code) === empCode)
    : null;
  const callerRole = caller
    ? String(caller.role || 'staff').trim().toLowerCase()
    : String(payload.role || '').trim().toLowerCase();
  const report = apiGetReports({
    mode: 'daily',
    date: dateStr,
    emp_code: empCode,
    role: callerRole
  });
  const attAll = sheetToObjects(SHEETS.ATTENDANCE);
  const leavesAll = sheetToObjects(SHEETS.LEAVES).filter(l => l.status === 'อนุมัติ');
  const tripsAll = sheetToObjects(SHEETS.TRIPS);

  let personalStats = null;
  if (empCode) {
    const monthPrefix = dateStr.slice(0, 7);
    const monthRows = attAll.filter(a =>
      normalizeCode(a.emp_code) === empCode &&
      normalizeDate(a.date).slice(0, 7) === monthPrefix
    );
    const presentDates = new Set(monthRows.filter(a => a.type === 'เข้า').map(a => normalizeDate(a.date)));
    const lateDays = new Set(monthRows.filter(a => a.type === 'เข้า' && a.status === 'มาสาย').map(a => normalizeDate(a.date)));
    let leaveDays = 0;
    leavesAll.filter(l => normalizeCode(l.emp_code) === empCode).forEach(l => {
      const start = normalizeDate(l.start_date);
      const end = normalizeDate(l.end_date);
      if (start.slice(0, 7) === monthPrefix || end.slice(0, 7) === monthPrefix) {
        const cursor = new Date(start + 'T12:00:00');
        const endDate = new Date(end + 'T12:00:00');
        while (cursor <= endDate) {
          const ds = Utilities.formatDate(cursor, TZ, 'yyyy-MM-dd');
          if (ds.slice(0, 7) === monthPrefix) leaveDays++;
          cursor.setDate(cursor.getDate() + 1);
        }
      }
    });
    const todayRows = attAll.filter(a =>
      normalizeCode(a.emp_code) === empCode &&
      normalizeDate(a.date) === dateStr
    );
    personalStats = {
      month: monthPrefix,
      presentDays: presentDates.size,
      lateDays: lateDays.size,
      leaveDays,
      tripDays: tripsAll.filter(t =>
        normalizeCode(t.emp_code) === empCode &&
        dateStr.slice(0, 7) === monthPrefix &&
        normalizeDate(t.start_date) <= dateStr &&
        normalizeDate(t.end_date) >= dateStr
      ).length,
      inTime: todayRows.find(a => a.type === 'เข้า') ? normalizeTime(todayRows.find(a => a.type === 'เข้า').time) : '',
      outTime: todayRows.find(a => a.type === 'ออก') ? normalizeTime(todayRows.find(a => a.type === 'ออก').time) : ''
    };
  }

  // คำนวณกราฟแท่งย้อนหลัง 7 วัน
  const labels = [];
  const presentArr = [];
  const lateArr = [];
  const leaveArr = [];
  const tripArr = [];

  const baseDate = new Date(dateStr + 'T12:00:00');

  for (let i = 6; i >= 0; i--) {
    const d = new Date(baseDate.getTime());
    d.setDate(d.getDate() - i);
    const ds = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    labels.push(Utilities.formatDate(d, TZ, 'dd/MM'));

    const seenIn = {};
    attAll.forEach(a => {
      if (normalizeDate(a.date) === ds && a.type === 'เข้า') {
        const ec = normalizeCode(a.emp_code);
        if (!seenIn[ec]) seenIn[ec] = a.status;
      }
    });

    let p = 0, lt = 0;
    Object.values(seenIn).forEach(st => { if (st === 'มาสาย') lt++; else p++; });
    const lv = new Set(leavesAll.filter(l => ds >= normalizeDate(l.start_date) && ds <= normalizeDate(l.end_date)).map(l => normalizeCode(l.emp_code))).size;
    const tr = new Set(tripsAll.filter(t => ds >= normalizeDate(t.start_date) && ds <= normalizeDate(t.end_date)).map(t => normalizeCode(t.emp_code))).size;

    presentArr.push(p);
    lateArr.push(lt);
    leaveArr.push(lv);
    tripArr.push(tr);
  }

  const recentLogs = attAll
    .filter(a => normalizeDate(a.date) === dateStr && (!empCode || normalizeCode(a.emp_code) === empCode))
    .map(a => ({
      emp_code: normalizeCode(a.emp_code),
      name: a.name,
      type: a.type,
      time: normalizeTime(a.time),
      method: a.method,
      status: a.status
    }))
    .reverse()
    .slice(0, 10);

  return {
    success: true,
    date: dateStr,
    summary: report.summary,
    isHoliday: report.isHoliday,
    holidayName: report.holidayName,
    trend: { labels, present: presentArr, late: lateArr, leave: leaveArr, trip: tripArr },
    recentLogs,
    personalStats,
    pendingChecker: countPendingLeavesForRole('checker'),
    pendingDirector: countPendingLeavesForRole('director')
  };
}

/* ==================== LEAVES & QUOTAS ==================== */

function getHolidayMap() {
  const map = {};
  sheetToObjects(SHEETS.HOLIDAYS).forEach(h => {
    const ds = normalizeDate(h.date);
    if (ds && String(h.is_working_day || 'NO').toUpperCase() !== 'YES') {
      map[ds] = String(h.holiday_name || 'วันหยุดราชการ');
    }
  });
  return map;
}

function countWorkingDays(startStr, endStr, holidayMap) {
  const s = new Date(normalizeDate(startStr) + 'T12:00:00');
  const e = new Date(normalizeDate(endStr) + 'T12:00:00');
  if (isNaN(s.getTime()) || isNaN(e.getTime()) || e < s) return 0;
  let count = 0;
  const cur = new Date(s.getTime());
  while (cur <= e) {
    const dow = cur.getDay();
    const ds = Utilities.formatDate(cur, TZ, 'yyyy-MM-dd');
    if (dow !== 0 && dow !== 6 && !holidayMap[ds]) {
      count++;
    }
    cur.setDate(cur.getDate() + 1);
  }
  return count;
}

function apiGetLeaveQuotas(payload) {
  const fy = Number(payload.fiscal_year || getCurrentFiscalYearBE());
  const rows = sheetToObjects(SHEETS.QUOTAS);
  let filtered = rows.filter(r => Number(r.fiscal_year) === fy);
  if (filtered.length === 0) filtered = rows;
  return {
    success: true,
    fiscal_year: fy,
    quotas: filtered.map(r => ({
      fiscal_year: Number(r.fiscal_year),
      leave_type: String(r.leave_type),
      max_days_per_year: Number(r.max_days_per_year || 0),
      max_times_per_year: Number(r.max_times_per_year || 0)
    }))
  };
}

function apiSaveLeaveQuota(payload) {
  const fy = Number(payload.fiscal_year || getCurrentFiscalYearBE());
  const lt = String(payload.leave_type || '').trim();
  const maxDays = Number(payload.max_days_per_year || 0);
  const maxTimes = Number(payload.max_times_per_year || 0);
  if (!lt) return { success: false, message: 'กรุณาระบุประเภทการลา' };

  const sh = getSheet(SHEETS.QUOTAS);
  const rows = sheetToObjects(SHEETS.QUOTAS);
  const existing = rows.find(r => Number(r.fiscal_year) === fy && String(r.leave_type) === lt);
  if (existing) {
    sh.getRange(existing._rowIndex, 3, 1, 2).setValues([[maxDays, maxTimes]]);
  } else {
    sh.appendRow([fy, lt, maxDays, maxTimes]);
  }
  return { success: true, message: 'บันทึกโควต้าการลาเรียบร้อยแล้ว' };
}

function apiGetLeaveBalance(payload) {
  const empCode = normalizeCode(payload.emp_code);
  const fy = Number(payload.fiscal_year || getCurrentFiscalYearBE());
  const range = getFiscalYearDateRange(fy);
  const quotasRes = apiGetLeaveQuotas({ fiscal_year: fy });
  const leaves = sheetToObjects(SHEETS.LEAVES).filter(l =>
    normalizeCode(l.emp_code) === empCode &&
    l.status === 'อนุมัติ' &&
    normalizeDate(l.start_date) >= range.start &&
    normalizeDate(l.start_date) <= range.end
  );

  const balances = quotasRes.quotas.map(q => {
    const matched = leaves.filter(l => String(l.leave_type) === q.leave_type);
    const usedDays = matched.reduce((sum, l) => sum + Number(l.total_days || 0), 0);
    const usedTimes = matched.length;
    return {
      leave_type: q.leave_type,
      max_days: q.max_days_per_year,
      used_days: usedDays,
      remaining_days: Math.max(0, q.max_days_per_year - usedDays),
      used_times: usedTimes,
      max_times: q.max_times_per_year
    };
  });

  return { success: true, fiscal_year: fy, emp_code: empCode, balances };
}

function apiGetLeaves(payload) {
  const role = String(payload.role || 'staff').toLowerCase();
  const empCode = normalizeCode(payload.emp_code || '');
  const rows = sheetToObjects(SHEETS.LEAVES);

  const filtered = rows.filter(l => {
    if (role === 'staff' && empCode) return normalizeCode(l.emp_code) === empCode;
    return true;
  }).map(l => ({
    leave_id: l.leave_id,
    emp_code: normalizeCode(l.emp_code),
    name: l.name,
    leave_type: l.leave_type,
    start_date: normalizeDate(l.start_date),
    end_date: normalizeDate(l.end_date),
    total_days: Number(l.total_days || 0),
    reason: l.reason,
    status: l.status,
    checker_email: l.checker_email,
    checker_note: l.checker_note,
    checker_date: normalizeDate(l.checker_date),
    director_email: l.director_email,
    director_note: l.director_note,
    director_date: normalizeDate(l.director_date),
    created_at: l.created_at
  })).reverse();

  return { success: true, leaves: filtered };
}

function apiSubmitLeave(payload) {
  const empCode = normalizeCode(payload.emp_code);
  const leaveType = String(payload.leave_type || '').trim();
  const startDate = normalizeDate(payload.start_date);
  const endDate = normalizeDate(payload.end_date);
  const reason = String(payload.reason || '').trim();

  if (!empCode || !leaveType || !startDate || !endDate) {
    return { success: false, message: 'กรุณากรอกข้อมูลการลาให้ครบถ้วน' };
  }

  const users = sheetToObjects(SHEETS.TEACHER);
  const user = users.find(u => normalizeCode(u.code) === empCode);
  if (!user) return { success: false, message: 'ไม่พบข้อมูลบุคลากร' };

  const holidayMap = getHolidayMap();
  const totalDays = payload.total_days ? Number(payload.total_days) : countWorkingDays(startDate, endDate, holidayMap);
  if (totalDays <= 0) {
    return { success: false, message: 'ช่วงวันที่เลือกไม่มีวันทำการ กรุณาตรวจสอบวันที่ลา' };
  }

  // ตรวจสอบสิทธิ์คงเหลืออัตโนมัติ
  const fy = getCurrentFiscalYearBE(startDate);
  const bal = apiGetLeaveBalance({ emp_code: empCode, fiscal_year: fy });
  const quotaItem = bal.balances.find(b => b.leave_type === leaveType);
  if (quotaItem && quotaItem.max_days > 0 && totalDays > quotaItem.remaining_days) {
    return {
      success: false,
      message: `สิทธิ์${leaveType}คงเหลือไม่เพียงพอ (คงเหลือ ${quotaItem.remaining_days} วัน, ขอลา ${totalDays} วัน)`
    };
  }

  const sh = getSheet(SHEETS.LEAVES);
  const leaveId = `LV${fy}-${String(sh.getLastRow()).padStart(4, '0')}`;
  sh.appendRow([
    leaveId,
    asTextCell(empCode),
    String(user.name),
    leaveType,
    asTextCell(startDate),
    asTextCell(endDate),
    totalDays,
    reason,
    'รอตรวจสอบ',
    '', '', '', '', '', '',
    asTextCell(nowTimestamp())
  ]);

  return { success: true, leave_id: leaveId, total_days: totalDays, message: `ยื่นใบลาสำเร็จ (${leaveId} - ${totalDays} วันทำการ)` };
}

function apiApproveLeave(payload) {
  const leaveId = String(payload.leave_id || '').trim();
  const decision = String(payload.decision || '').trim(); // 'approve' | 'reject'
  const actorRole = String(payload.actor_role || '').toLowerCase();
  const actorEmail = String(payload.actor_email || '').trim().toLowerCase();
  const note = String(payload.note || '').trim();
  const step = String(payload.step || (actorRole === 'director' ? 'director' : 'checker')).toLowerCase();

  if (!leaveId) return { success: false, message: 'ไม่พบเลขที่ใบลา' };

  const sh = getSheet(SHEETS.LEAVES);
  const rows = sheetToObjects(SHEETS.LEAVES);
  const target = rows.find(r => String(r.leave_id) === leaveId);
  if (!target) return { success: false, message: 'ไม่พบรายการใบลา' };

  const today = nowDate();
  if (step === 'checker') {
    const newStatus = decision === 'approve' ? 'รอผู้อำนวยการอนุมัติ' : 'ไม่อนุญาต';
    sh.getRange(target._rowIndex, 9).setValue(newStatus);
    sh.getRange(target._rowIndex, 10, 1, 3).setValues([[actorEmail, note, asTextCell(today)]]);
    return { success: true, status: newStatus, message: `บันทึกผลการตรวจสอบใบลา ${leaveId} (${newStatus}) เรียบร้อยแล้ว` };
  } else {
    const newStatus = decision === 'approve' ? 'อนุมัติ' : 'ไม่อนุญาต';
    sh.getRange(target._rowIndex, 9).setValue(newStatus);
    sh.getRange(target._rowIndex, 13, 1, 3).setValues([[actorEmail, note, asTextCell(today)]]);
    return { success: true, status: newStatus, message: `บันทึกผลการพิจารณาใบลา ${leaveId} (${newStatus}) เรียบร้อยแล้ว` };
  }
}

/* ==================== OFFICIAL TRIPS ==================== */

function apiGetTrips(payload) {
  const rows = sheetToObjects(SHEETS.TRIPS);
  const empCode = payload.emp_code ? normalizeCode(payload.emp_code) : '';
  const trips = rows.filter(t => !empCode || normalizeCode(t.emp_code) === empCode).map(t => ({
    trip_id: t.trip_id,
    emp_code: normalizeCode(t.emp_code),
    name: t.name,
    title: t.title,
    location: t.location,
    start_date: normalizeDate(t.start_date),
    end_date: normalizeDate(t.end_date),
    doc_no: t.doc_no,
    created_at: t.created_at
  })).reverse();
  return { success: true, trips };
}

function apiSubmitTrip(payload) {
  const empCode = normalizeCode(payload.emp_code);
  const title = String(payload.title || '').trim();
  const location = String(payload.location || '').trim();
  const startDate = normalizeDate(payload.start_date);
  const endDate = normalizeDate(payload.end_date);
  const docNo = String(payload.doc_no || '').trim();

  if (!empCode || !title || !startDate || !endDate) {
    return { success: false, message: 'กรุณากรอกข้อมูลการไปราชการให้ครบถ้วน' };
  }
  const users = sheetToObjects(SHEETS.TEACHER);
  const user = users.find(u => normalizeCode(u.code) === empCode);
  if (!user) return { success: false, message: 'ไม่พบข้อมูลบุคลากร' };

  const sh = getSheet(SHEETS.TRIPS);
  const tripId = 'TR' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss');
  sh.appendRow([
    tripId,
    asTextCell(empCode),
    String(user.name),
    title,
    location,
    asTextCell(startDate),
    asTextCell(endDate),
    docNo,
    asTextCell(nowTimestamp())
  ]);
  return { success: true, trip_id: tripId, message: 'บันทึกการไปราชการเรียบร้อยแล้ว' };
}

function apiDeleteTrip(payload) {
  const tripId = String(payload.trip_id || '').trim();
  const sh = getSheet(SHEETS.TRIPS);
  const rows = sheetToObjects(SHEETS.TRIPS);
  const target = rows.find(r => String(r.trip_id) === tripId);
  if (!target) return { success: false, message: 'ไม่พบรายการไปราชการ' };
  sh.deleteRow(target._rowIndex);
  return { success: true, message: 'ลบรายการไปราชการเรียบร้อยแล้ว' };
}

/* ==================== HOLIDAYS ==================== */

function apiGetHolidays() {
  const rows = sheetToObjects(SHEETS.HOLIDAYS).map(h => ({
    date: normalizeDate(h.date),
    holiday_name: String(h.holiday_name || ''),
    is_working_day: String(h.is_working_day || 'NO')
  })).sort((a, b) => a.date.localeCompare(b.date));
  return { success: true, holidays: rows };
}

function apiSaveHoliday(payload) {
  const date = normalizeDate(payload.date);
  const name = String(payload.holiday_name || '').trim();
  const isWork = String(payload.is_working_day || 'NO').toUpperCase();
  if (!date || !name) return { success: false, message: 'กรุณาระบุวันที่และชื่อวันหยุด' };

  const sh = getSheet(SHEETS.HOLIDAYS);
  const rows = sheetToObjects(SHEETS.HOLIDAYS);
  const existing = rows.find(r => normalizeDate(r.date) === date);
  if (existing) {
    sh.getRange(existing._rowIndex, 2, 1, 2).setValues([[name, isWork]]);
  } else {
    sh.appendRow([asTextCell(date), name, isWork]);
  }
  return { success: true, message: 'บันทึกวันหยุดเรียบร้อยแล้ว' };
}

function apiDeleteHoliday(payload) {
  const date = normalizeDate(payload.date);
  const sh = getSheet(SHEETS.HOLIDAYS);
  const rows = sheetToObjects(SHEETS.HOLIDAYS);
  const target = rows.find(r => normalizeDate(r.date) === date);
  if (!target) return { success: false, message: 'ไม่พบวันหยุดที่ระบุ' };
  sh.deleteRow(target._rowIndex);
  return { success: true, message: 'ลบวันหยุดเรียบร้อยแล้ว' };
}

/* ==================== REPORTS (DAILY / MONTHLY / YEARLY) ==================== */

function apiGetReports(payload) {
  const mode = String(payload.mode || 'daily').toLowerCase(); // daily | monthly | yearly
  const role = String(payload.role || '').trim().toLowerCase();
  let allUsers = sheetToObjects(SHEETS.TEACHER).filter(u => String(u.status || 'active').toLowerCase() !== 'inactive');
  const callerCode = normalizeCode(payload.emp_code || '');
  const callerUser = callerCode
    ? allUsers.find(u => normalizeCode(u.code) === callerCode)
    : null;
  const effectiveRole = callerUser
    ? String(callerUser.role || 'staff').trim().toLowerCase()
    : role;
  const isAdmin = effectiveRole === 'admin';
  const filterEmp = isAdmin ? '' : callerCode;
  let users = allUsers;
  if (filterEmp) {
    users = users.filter(u => normalizeCode(u.code) === filterEmp);
  } else if (!isAdmin) {
    users = [];
  }
  const attRows = sheetToObjects(SHEETS.ATTENDANCE);
  const leaveRows = sheetToObjects(SHEETS.LEAVES).filter(l => l.status === 'อนุมัติ');
  const tripRows = sheetToObjects(SHEETS.TRIPS);
  const holidayMap = getHolidayMap();

  if (mode === 'daily') {
    const dateStr = normalizeDate(payload.date || nowDate());
    const dow = new Date(dateStr + 'T12:00:00').getDay();
    const isWeekend = (dow === 0 || dow === 6);
    const isHoliday = isWeekend || !!holidayMap[dateStr];
    const holidayName = holidayMap[dateStr] || (isWeekend ? 'วันหยุดสุดสัปดาห์' : '');

    const summary = { total: users.length, normal: 0, late: 0, leave: 0, trip: 0, absent: 0 };
    const rows = users.map(u => {
      const code = normalizeCode(u.code);
      const dayAtt = attRows.filter(a => normalizeDate(a.date) === dateStr && normalizeCode(a.emp_code) === code);
      const checkIn = dayAtt.find(a => a.type === 'เข้า');
      const checkOut = dayAtt.slice().reverse().find(a => a.type === 'ออก');
      const trip = tripRows.find(t => normalizeCode(t.emp_code) === code && dateStr >= normalizeDate(t.start_date) && dateStr <= normalizeDate(t.end_date));
      const leave = leaveRows.find(l => normalizeCode(l.emp_code) === code && dateStr >= normalizeDate(l.start_date) && dateStr <= normalizeDate(l.end_date));

      let status = 'ปกติ';
      let note = '';
      if (trip) {
        status = 'ไปราชการ';
        note = trip.title;
        summary.trip++;
      } else if (leave) {
        status = 'ลา';
        note = leave.leave_type;
        summary.leave++;
      } else if (checkIn) {
        status = checkIn.status === 'มาสาย' ? 'มาสาย' : 'ปกติ';
        note = checkIn.method;
        if (status === 'มาสาย') summary.late++; else summary.normal++;
      } else if (isHoliday) {
        status = 'วันหยุด';
        note = holidayName;
      } else {
        status = 'ขาด';
        summary.absent++;
      }

      return {
        emp_code: code,
        name: u.name,
        position: u.image,
        group: u.group || '',
        time_in: checkIn ? normalizeTime(checkIn.time).slice(0, 5) : '-',
        time_out: checkOut ? normalizeTime(checkOut.time).slice(0, 5) : '-',
        method: checkIn ? checkIn.method : '-',
        status,
        note
      };
    });

    return { success: true, mode: 'daily', date: dateStr, isHoliday, holidayName, summary, rows };
  }

  // Monthly / Yearly
  let startStr = '', endStr = '';
  if (mode === 'monthly') {
    const ym = String(payload.month || nowDate().slice(0, 7)); // YYYY-MM
    const [y, m] = ym.split('-').map(Number);
    const lastDay = new Date(y, m, 0).getDate();
    startStr = `${ym}-01`;
    endStr = `${ym}-${String(lastDay).padStart(2, '0')}`;
  } else {
    const yr = String(payload.year || nowDate().slice(0, 4));
    startStr = `${yr}-01-01`;
    endStr = `${yr}-12-31`;
  }

  // นับวันทำงานที่ผ่านมาแล้ว (ไม่เกินวันนี้)
  const todayStr = nowDate();
  const effectiveEnd = endStr < todayStr ? endStr : todayStr;
  const workingDates = [];
  if (effectiveEnd >= startStr) {
    const cur = new Date(startStr + 'T12:00:00');
    const endD = new Date(effectiveEnd + 'T12:00:00');
    while (cur <= endD) {
      const ds = Utilities.formatDate(cur, TZ, 'yyyy-MM-dd');
      const dow = cur.getDay();
      if (dow !== 0 && dow !== 6 && !holidayMap[ds]) workingDates.push(ds);
      cur.setDate(cur.getDate() + 1);
    }
  }

  const rows = users.map(u => {
    const code = normalizeCode(u.code);
    let normal = 0, late = 0, leave = 0, trip = 0, absent = 0;

    workingDates.forEach(ds => {
      const isTrip = tripRows.some(t => normalizeCode(t.emp_code) === code && ds >= normalizeDate(t.start_date) && ds <= normalizeDate(t.end_date));
      if (isTrip) { trip++; return; }
      const isLeave = leaveRows.some(l => normalizeCode(l.emp_code) === code && ds >= normalizeDate(l.start_date) && ds <= normalizeDate(l.end_date));
      if (isLeave) { leave++; return; }
      const checkIn = attRows.find(a => normalizeDate(a.date) === ds && normalizeCode(a.emp_code) === code && a.type === 'เข้า');
      if (checkIn) {
        if (checkIn.status === 'มาสาย') late++; else normal++;
      } else {
        absent++;
      }
    });

    return {
      emp_code: code,
      name: u.name,
      position: u.image,
      group: u.group || '',
      working_days: workingDates.length,
      normal, late, leave, trip, absent
    };
  });

  return { success: true, mode, start_date: startStr, end_date: endStr, total_working_days: workingDates.length, rows };
}