# Chengdu & Xiling Trip 2027 🐼🏂

แอปแพลนทริป (PWA) โฮสต์บน GitHub Pages — ข้อมูลซิงก์สดกับ Google Sheet ผ่าน Apps Script API

- `index.html` / `sw.js` / `manifest.json` — หน้าเว็บ (อัปเดตด้วย `git push` เท่านั้น)
- `gas/Code.gs` — โค้ดหลังบ้านบน Apps Script (วางครั้งเดียว)
- `config.js` — ใส่ URL `/exec` ของ Apps Script (หรือเปิดเว็บครั้งแรกด้วย `?api=<URL>`)

## ตั้งค่าครั้งเดียว
1. Apps Script: วาง `gas/Code.gs` → Deploy → Web app → Execute as **Me**, Who has access **Anyone** → คัดลอก URL `/exec`
2. เปิด `https://looknamx.github.io/chengdu-xiling-2027/?api=<URL /exec>` หนึ่งครั้ง แล้วกด Add to Home Screen
