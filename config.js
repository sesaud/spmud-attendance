/**
 * ไฟล์ตั้งค่าระบบและฟังก์ชันกลาง (ใช้ร่วมกันทั้ง index.html และ scan.html)
 * สำนักงานเขตพื้นที่การศึกษามัธยมศึกษาอุดรธานี (สพม.อุดรธานี)
 */
window.APP_CONFIG = {
  // เปลี่ยน URL นี้เป็น URL ที่ได้จากการ Deploy Apps Script Web App (/exec)
  GAS_API_URL: 'https://script.google.com/macros/s/AKfycbwyL1H-57aVrcb4wRkoHoCp4WLF25nPfX3dMG7Y62baU6X5BS6uwhNuD2sKfB76YFIG/exec',

  OFFICE_NAME: 'สำนักงานเขตพื้นที่การศึกษามัธยมศึกษาอุดรธานี',
  OFFICE_SHORT: 'สพม.อุดรธานี',
  FOOTER_TEXT: 'พัฒนาระบบโดยกลุ่ม DLICT สำนักงานเขตพื้นที่การศึกษามัธยมศึกษาอุดรธานี',

  // พิกัดตั้งต้น (อ.เมืองอุดรธานี — แอดมินสามารถปรับแต่งหรือวาดใหม่บนแผนที่ได้ในหน้า Settings)
  DEFAULT_LAT: 17.3965,
  DEFAULT_LNG: 102.7932,

  // ใส่ Google Maps JavaScript API Key หากต้องการใช้ Google Maps Drawing
  // หากเว้นว่าง ('') ระบบจะใช้ Leaflet.js + Leaflet.draw (OpenStreetMap / ดาวเทียม) อัตโนมัติ
  GOOGLE_MAPS_API_KEY: '',

  // โมเดล Face Recognition (@vladmandic/face-api บน CDN)
  FACE_MODEL_URL: 'https://cdn.jsdelivr.net/npm/@vladmandic/face-api@1.7.13/model',
  FACE_MATCH_THRESHOLD: 0.48,

  // URL โลโก้หน่วยงาน (เว้นว่างเพื่อใช้ตราสัญลักษณ์ SVG ในตัว หรือใส่ลิงก์ PNG)
  LOGO_URL: './logoสพมai.png'
};

/** ตราสัญลักษณ์ SVG สำรองกรณีไม่ระบุ LOGO_URL */
window.SPMU_LOGO_SVG = `
<svg viewBox="0 0 100 100" class="w-full h-full" xmlns="http://www.w3.org/2000/svg">
  <defs>
    <linearGradient id="spmuGrad" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#1e3a8a"/>
      <stop offset="100%" stop-color="#3b82f6"/>
    </linearGradient>
  </defs>
  <circle cx="50" cy="50" r="46" fill="url(#spmuGrad)" stroke="#eff6ff" stroke-width="4"/>
  <circle cx="50" cy="50" r="38" fill="none" stroke="#bfdbfe" stroke-width="1.5" stroke-dasharray="3,2"/>
  <path d="M50 20 L62 38 L56 38 L56 54 L66 54 L50 74 L34 54 L44 54 L44 38 L38 38 Z" fill="#ffffff" opacity="0.95"/>
  <text x="50" y="88" font-size="9.5" text-anchor="middle" fill="#eff6ff" font-weight="bold" font-family="Sarabun, sans-serif">สพม.อด.</text>
</svg>`;

/** เรียก GET API ไปยัง Apps Script */
window.apiGet = async function (action, params = {}) {
  const url = new URL(window.APP_CONFIG.GAS_API_URL);
  url.searchParams.set('action', action);
  Object.keys(params).forEach(k => {
    if (params[k] !== undefined && params[k] !== null && params[k] !== '') {
      url.searchParams.set(k, params[k]);
    }
  });
  const res = await fetch(url.toString(), { method: 'GET', redirect: 'follow' });
  if (!res.ok) throw new Error(`HTTP Error ${res.status}`);
  return await res.json();
};

/** เรียก POST API ด้วย Content-Type: text/plain เพื่อหลีกเลี่ยง CORS Preflight (OPTIONS) */
window.apiPost = async function (action, body = {}) {
  const res = await fetch(window.APP_CONFIG.GAS_API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action, ...body }),
    redirect: 'follow'
  });
  if (!res.ok) throw new Error(`HTTP Error ${res.status}`);
  return await res.json();
};

/** แปลงวันที่เป็นรูปแบบไทยสั้น เช่น 24 ธ.ค. 2569 */
window.formatThaiDate = function (dateStr) {
  if (!dateStr) return '-';
  const months = ['', 'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  const p = String(dateStr).slice(0, 10).split('-');
  if (p.length !== 3) return dateStr;
  return `${parseInt(p[2], 10)} ${months[parseInt(p[1], 10)]} ${parseInt(p[0], 10) + 543}`;
};

window.formatThaiDateFull = function (dateStr) {
  if (!dateStr) return '-';
  const months = ['', 'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
  const p = String(dateStr).slice(0, 10).split('-');
  if (p.length !== 3) return dateStr;
  return `${parseInt(p[2], 10)} ${months[parseInt(p[1], 10)]} ${parseInt(p[0], 10) + 543}`;
};

/* ==================== GEOFENCING MATH ==================== */

window.haversineDistance = function (lat1, lng1, lat2, lng2) {
  const R = 6371000;
  const toRad = d => d * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLng = toRad(lng2 - lng1);
  const a = Math.sin(dLat / 2) ** 2 +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
            Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
};

window.isPointInPolygon = function (lat, lng, polygon) {
  let inside = false;
  for (let i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
    const yi = Number(polygon[i][0]), xi = Number(polygon[i][1]);
    const yj = Number(polygon[j][0]), xj = Number(polygon[j][1]);
    const intersect = ((yi > lat) !== (yj > lat)) &&
      (lng < (xj - xi) * (lat - yi) / ((yj - yi) || 1e-12) + xi);
    if (intersect) inside = !inside;
  }
  return inside;
};

window.distancePointToSegmentMeters = function (lat, lng, lat1, lng1, lat2, lng2) {
  const cosLat = Math.cos(lat * Math.PI / 180);
  const mLat = 111320;
  const mLng = 111320 * cosLat;
  const ax = (lng1 - lng) * mLng, ay = (lat1 - lat) * mLat;
  const bx = (lng2 - lng) * mLng, by = (lat2 - lat) * mLat;
  const dx = bx - ax, dy = by - ay;
  const lenSq = dx * dx + dy * dy;
  let t = lenSq === 0 ? 0 : ((-ax) * dx + (-ay) * dy) / lenSq;
  t = Math.max(0, Math.min(1, t));
  return Math.hypot(ax + t * dx, ay + t * dy);
};

window.checkGeofenceLocal = function (lat, lng, settings) {
  if (!settings || lat === null || lng === null || isNaN(lat) || isNaN(lng)) {
    return { inside: false, distance: null, label: 'กำลังค้นหาตำแหน่ง GPS...' };
  }
  const mode = (settings.gps_mode || 'radius').toLowerCase();
  const polygon = Array.isArray(settings.office_geofence_polygon) ? settings.office_geofence_polygon : [];

  if (mode === 'polygon' && polygon.length >= 3) {
    if (window.isPointInPolygon(lat, lng, polygon)) {
      return { inside: true, distance: 0, mode: 'polygon', label: `อยู่ในพื้นที่ ${window.APP_CONFIG.OFFICE_SHORT}` };
    }
    let minD = Infinity;
    for (let i = 0; i < polygon.length; i++) {
      const j = (i + 1) % polygon.length;
      const d = window.distancePointToSegmentMeters(lat, lng, polygon[i][0], polygon[i][1], polygon[j][0], polygon[j][1]);
      if (d < minD) minD = d;
    }
    const dist = Math.round(minD);
    return { inside: false, distance: dist, mode: 'polygon', label: `อยู่นอกพื้นที่ (ห่างจากขอบเขต ${dist} เมตร)` };
  }

  const officeLat = parseFloat(settings.office_lat ?? window.APP_CONFIG.DEFAULT_LAT);
  const officeLng = parseFloat(settings.office_lng ?? window.APP_CONFIG.DEFAULT_LNG);
  const radius = parseFloat(settings.gps_radius_meters ?? 200);
  const d = window.haversineDistance(lat, lng, officeLat, officeLng);
  if (d <= radius) {
    return { inside: true, distance: Math.round(d), mode: 'radius', label: `อยู่ในพื้นที่ ${window.APP_CONFIG.OFFICE_SHORT} (${Math.round(d)} ม.)` };
  }
  const out = Math.round(d - radius);
  return { inside: false, distance: out, mode: 'radius', label: `อยู่นอกพื้นที่ (ห่างจากขอบเขต ${out} เมตร)` };
};
