# UAV-HAPS · PPM Dashboard

แดชบอร์ดบริหารพอร์ตโฟลิโอโครงการ (Portfolio Project Management) แบบ **ไฟล์เดียว** สำหรับติดตาม–ประเมิน–แจ้งเตือนสถานะโครงการวิจัย
_"อากาศยานไร้คนขับเพื่อการจำลองสถานีเครือข่ายการสื่อสารระดับสูง"_ (บพข. / PMUC FY2569 · TRL 4→7)

A self-contained, single-file **Portfolio Project Management** dashboard to track, evaluate, and alert on a research project's outputs, timeline, deliverables, budget burn-rate, and risk — grounded in PPM principles.

![type](https://img.shields.io/badge/type-single--file%20HTML-blue) ![deps](https://img.shields.io/badge/dependencies-none-brightgreen) ![i18n](https://img.shields.io/badge/lang-TH%20%2F%20EN-orange)

---

## ✨ คุณสมบัติ / Features

- **หน้าปัดเข็ม (gauges):** ความคืบหน้ารวม, ดัชนีตารางเวลา (SPI), ระดับ TRL, สมรรถนะเทคนิค (เพดานบิน/ระยะสื่อสาร/เวลาบิน/อัตราข้อมูล), Burn-rate งบประมาณ + CPI, และดัชนีความเสี่ยงรวม
- **ทะเบียนสิ่งส่งมอบ 7 รายการ** ถ่วงน้ำหนักรวม 100% ผูกกับ TRL — แก้สถานะ/% ได้ในหน้า
- **Gantt 12 เดือน · S-curve แผน vs จริง · แผนภูมิ Benefit/Cost 5 ปี**
- **RAG health · สัญญาณเตือนตามกฎ · ตารางสรุป 3 ฝ่าย (ธรรมาภิบาล)**
- สลับ **ไทย/EN**, โหมด **สว่าง/มืด**, บันทึกอัตโนมัติใน `localStorage`
- ไม่มี dependency ภายนอก ทำงานออฟไลน์ 100% เปิดจากไฟล์ `file://` ได้เลย

## 🚀 เริ่มใช้ / Quick start

เปิด **`PPM-Dashboard.html`** ด้วยเบราว์เซอร์ (ดับเบิลคลิก) — เท่านั้น

## 🔌 อัปเดตด้วยข้อมูลจริง / Connect real data

ลำดับความสำคัญของข้อมูล: **การแก้ในหน้า (localStorage) › ไฟล์ `ppm-data.js` › ค่าตั้งต้นจากข้อเสนอ**

**วิธี A — นำเข้าในหน้า (ง่ายสุด):** กดปุ่ม *"ดาวน์โหลดเทมเพลต CSV"* → กรอกค่า → กด *"นำเข้าไฟล์"* (หรือลากไฟล์มาวาง)

**วิธี B — สร้างไฟล์ override ด้วยสคริปต์:**
```bash
python3 build_ppm_data.py ppm-progress.csv --budget "งบประมาณ.xlsx"
```
สร้าง `ppm-data.js` วางข้างไฟล์ HTML แล้วเปิดใหม่ (ใช้เฉพาะ Python stdlib — ไม่ต้องติดตั้งอะไร)

รูปแบบ `ppm-progress.csv` ดูได้จาก [`ppm-progress-template.csv`](ppm-progress-template.csv) — รองรับสถานะภาษาไทย (`เสร็จสิ้น`, `กำลังดำเนินการ`, `เสี่ยง`, `ล่าช้า`) และ `%` หลายแบบ (`70`, `70%`, `0.7`)

> หมายเหตุ: NRIIS ไม่มี public API และไฟล์รันแบบ `file://` จึงต้อง **export รายงานจาก NRIIS เป็น CSV แล้วนำเข้า** (สะพานผ่านไฟล์)

## 🗂 โครงสร้างข้อมูล — แหล่งเดียว (single source of truth)

**โค้ดอยู่ที่เดียว ข้อมูลจริงแยกออกมาเป็น overlay ในเครื่อง** (ไม่ต้องมีไฟล์แดชบอร์ด 2 ก๊อป)

- `PPM-Dashboard.html` = โค้ด + **ข้อมูลตัวอย่าง (public-safe)** → commit ขึ้น GitHub ได้ เป็นแหล่งความจริงเดียว
- `ppm-local.js` = **ข้อมูลจริงส่วนตัว** (ชื่อทีม, ความเห็นผู้ประเมิน) → อยู่ในเครื่องเท่านั้น (`.gitignore`)
- `ppm-data.js` = **tracking/งบ ที่ generate** จาก `build_ppm_data.py` → อยู่ในเครื่องเท่านั้น (`.gitignore`)

เปิดในเครื่อง = overlay ทับอัตโนมัติ เห็นข้อมูลจริงครบ · push ขึ้นเว็บ = สาธารณะเห็นเฉพาะข้อมูลตัวอย่าง
ทั้งสอง overlay ใช้ `Object.assign` จึงประกอบกันได้โดยไม่ทับกัน (แก้ `ppm-local.js` มือ, ให้สคริปต์คุมแค่ `ppm-data.js`)

## 📁 ไฟล์ในโปรเจกต์ / Files

| ไฟล์ | หน้าที่ | ขึ้น GitHub? |
|---|---|---|
| `PPM-Dashboard.html` | แดชบอร์ด (แอป + ข้อมูลตัวอย่าง) | ✅ |
| `build_ppm_data.py` | สร้าง `ppm-data.js` จาก CSV + Excel งบ | ✅ |
| `ppm-progress-template.csv` | เทมเพลตกรอกความก้าวหน้า | ✅ |
| `index.html` | รีไดเรกต์ไป `PPM-Dashboard.html` (Pages) | ✅ |
| `ppm-local.js` | **ข้อมูลจริงส่วนตัว** (ทีม/ประเด็น) | ❌ local only |
| `ppm-data.js` | **tracking/งบ ที่ generate** | ❌ local only |

## 🌐 เผยแพร่เป็นเว็บ (GitHub Pages)

Settings → Pages → Branch: `main` / root → Save
เปิดได้ที่ `https://<user>.github.io/<repo>/`

---

จัดทำสำหรับ ผศ.ดร.จิรศิลป์ จยาวรรณ · KMUTT
