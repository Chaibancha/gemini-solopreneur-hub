# 12_gemini_keyword_hub — PromptCraft TH (`/k/<keyword>` Passive Income Hub)

ระบบ **Gemini Interactive Prompt Hub + Ready-Made Digital Product Vending Machine** สำหรับขายไฟล์สำเร็จรูปซ้ำอัตโนมัติ 24 ชม. (ต้นทุนโฮสต์ `$0/เดือน` บน GitHub Pages)

## โครงสร้างโปรเจกต์
- `static/` — เว็บ Static พร้อม Deploy ขึ้น GitHub Pages (`./`, `./k/order/`, `./k/profit/`, `./k/staff/`, `./k/n8n/`, `./k/hook/`)
  - `static/assets/products_config.js` — ตั้งค่าลิงก์ Gumroad ของสินค้า (แก้บรรทัดเดียวแล้ว Push เพื่อเปิดปุ่มตัดบัตร)
- `scripts/build_hub_site.py` — ตัวสร้างหน้าเว็บ `/` และทั้ง 5 หน้า `/k/<slug>/`
- `scripts/build_order_pack.py` — ตัวสร้างสินค้าดิจิทัลชิ้นที่ 1 (`dist/gumroad_order_pack_v1.0.zip`: Excel สูตรจริง + เครื่องมือ PDPA ออฟไลน์ + 4 Gemini Gems + คู่มือ PDF) และภาพปก `1280×720`
- `scripts/build_all.py` — รันสร้างทั้งหมด + อัปเดต `data/health.json` (PSIC Health Contract v1.0)
- `tests/test_hub_and_pack.py` — ชุดทดสอบอัตโนมัติ

## คำสั่งใช้งานด่วน (Windows `cmd /c`)
```bat
cmd /c "cd /d D:\PSIC\projects\12_gemini_keyword_hub && python scripts/build_all.py"
cmd /c "cd /d D:\PSIC\projects\12_gemini_keyword_hub && python -m unittest discover -s tests -v"
```

## วิธีเปิดรับเงินจริงบน Gumroad (3 นาที)
1. อัปโหลดไฟล์ `dist/gumroad_order_pack_v1.0.zip` และภาพปก `dist/gumroad_listing_assets/gumroad_cover_1280x720.png` ขึ้น Gumroad โดยคัดลอกข้อความจาก `dist/gumroad_listing_assets/GUMROAD_LISTING_COPY.md`
2. นำลิงก์สินค้า Gumroad ที่ได้มาวางในช่อง `gumroadUrl` ของ `static/assets/products_config.js`
3. รัน `git add static/assets/products_config.js && git commit -m "Link live Gumroad URL" && git push`

> **PSIC Project Health Contract v1.0:** `data/health.json` (gitignored) สร้างอัตโนมัติโดย `scripts/build_all.py`
