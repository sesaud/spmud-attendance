# ระบบลงเวลาและบริหารงานบุคคล สพม.อุดรธานี

เว็บแอปนี้แยก Apps Script Web App เป็น backend และ HTML/CSS/JavaScript แบบ static เป็น frontend ใช้ Google Sheets เป็นฐานข้อมูล และ GitHub Pages สำหรับโฮสต์ frontend

## โครงสร้าง

- `code.gs`, `appsscript.json`: Apps Script backend และ manifest
- `index.html`, `scan.html`, `config.js`: frontend
- `manifest.json`, `sw.js`, `icon.svg`: PWA
- `.claspignore`: จำกัดไฟล์ที่ส่งขึ้น Apps Script
- `.github/workflows/deploy-pages.yml`: workflow deploy frontend แบบสั่งทำงานเอง

## ตั้งค่า Apps Script

1. ติดตั้ง Node.js และ clasp: `npm install -g @google/clasp`
2. เปิด Apps Script API ในการตั้งค่าบัญชี Google แล้วรัน `clasp login`
3. สร้าง Apps Script project หรือใช้ project ที่มีอยู่ แล้วคัดลอก Script ID
4. คัดลอก `.clasp.json.example` เป็น `.clasp.json` และใส่ Script ID ไฟล์นี้ถูก ignore จาก Git
5. รัน `clasp push` เพื่อส่ง `code.gs` และ `appsscript.json` ขึ้น Apps Script
6. เรียก `setupDatabase` หนึ่งครั้งจาก Apps Script แล้ว Deploy เป็น Web app ตามนโยบายการเข้าถึงของหน่วยงาน
7. ตั้งค่า Web App URL ใน `config.js` ที่ `GAS_API_URL`

อย่า commit `.clasp.json`, OAuth token หรือ credential ใด ๆ ลง GitHub

## ทดสอบ frontend ในเครื่อง

เปิดโฟลเดอร์ด้วย VS Code และใช้ Live Server หรือ static server อื่น จากนั้นเปิด `index.html` ผ่าน `localhost` เพื่อให้ service worker และการเข้าถึงกล้อง/ตำแหน่งทำงานใน secure context

## Deploy frontend ไป GitHub Pages

1. Push repository ไป GitHub และเลือก `Settings > Pages > Build and deployment > Source: GitHub Actions`
2. ที่แท็บ `Actions` เลือก `Deploy frontend to GitHub Pages` แล้วกด `Run workflow`
3. Workflow จะ stage เฉพาะไฟล์ frontend/PWA จึงไม่เผยแพร่ `code.gs` หรือไฟล์ตั้งค่า clasp
4. URL หลัง deploy จะแสดงใน job ของ workflow

## โหมดสแกนใบหน้าแบบ Kiosk

เปิด `scan.html?mode=face-kiosk` บนเครื่องที่จุดลงเวลาเพื่อเข้าโหมดสแกนโดยไม่ใช้บัญชีผู้ใช้ โหมดนี้ส่ง face descriptor ที่ตรวจพบไปให้ Apps Script จับคู่ฝั่ง server และไม่โหลด face descriptors หรือประวัติบุคลากรทั้งหมดลง browser ต้องเปิดใช้กล้องและตำแหน่งที่ตั้ง และตั้ง `GAS_API_URL` ให้ตรงกับ Web App deployment

โหมดนี้ปิดไว้โดยค่าเริ่มต้น (`face_kiosk_enabled=false` ในชีต `settings`) เปิดเป็น `true` ได้หลังผู้ดูแลทบทวนความเสี่ยงและอนุมัติการประมวลผลข้อมูลชีวมิติแล้วเท่านั้น

## ข้อกำหนดก่อนเปิดใช้จริง

โหมด kiosk ใช้ face recognition แต่ยังไม่มี liveness detection จึงอาจถูกหลอกด้วยภาพหรือวิดีโอ และไม่ควรใช้เป็นหลักฐานยืนยันตัวตนที่มีความเสี่ยงสูงจนกว่าจะเพิ่มการตรวจ liveness หรือปัจจัยยืนยันที่จุดลงเวลา นอกจากนี้ backend เดิมยังไม่มีการยืนยันตัวตนและตรวจสิทธิ์ในแต่ละ API action อย่างเพียงพอ; ฟังก์ชัน login ตรวจเพียงอีเมล ต้องเพิ่ม authentication/authorization ฝั่ง server และทดสอบทุก action ก่อนเปิดใช้ระบบหลักกับข้อมูลจริง ข้อมูล URL ของ Apps Script ใน `config.js` ไม่ใช่ secret และไม่ควรใช้เป็นกลไกควบคุมสิทธิ์