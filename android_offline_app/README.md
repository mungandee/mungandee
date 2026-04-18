# Android Offline App (แยกจากโปรเจกต์เดิม)

โฟลเดอร์นี้เป็นชุดสำหรับทำ APK โดยไม่ปนกับไฟล์หลัก

## โครงสร้าง

- `main.py` จุดเข้าแอปสำหรับ Android
- `webapp.py` UI 6 section (พร้อมสถานะ pending/confirmed)
- `app_core.py` โลจิกเดิมที่ตัด Excel ออก
- `vocab_engine.py` เอนจินแทนคำ (มี fallback เมื่อไม่มี `ahocorasick`)
- `buildozer.spec` ค่าบิลด์ APK (webview bootstrap)
- `prepare_data.py` คัดลอก `แทนคำ.json` และ `vocab.json` จาก `../data`

## วิธีใช้ในเครื่อง (ทดสอบก่อนบิลด์)

1. รัน `python prepare_data.py`
2. รัน `python main.py`
3. เปิด `http://127.0.0.1:5000`

## วิธีบิลด์ APK (ในโฟลเดอร์นี้)

1. เตรียมข้อมูล: `python prepare_data.py`
2. รัน Buildozer (ผ่าน Docker หรือ WSL):
   - `buildozer android debug`
3. จะได้ไฟล์ใน `bin/`

## วิธีรับ APK แบบสั้นที่สุด (CI)

1. Push โค้ดขึ้น GitHub
2. ไปที่ Actions -> `Build Android APK` -> `Run workflow`
3. รอ workflow จบ แล้วโหลด artifact ชื่อ `thaireplace-offline-apk`
4. แตก zip จะได้ไฟล์ `.apk` พร้อมติดตั้ง

## หมายเหตุข้อมูล

- ตอนแพ็กเป็น APK จะบรรจุ `data/*.json`
- ตอนรันแอปจริง ข้อมูลจะถูกคัดลอกไป `userdata/data` ครั้งแรก
- หลังจากนั้นการแก้คำศัพท์/บันทึก จะเขียนที่ `userdata/data/vocab.json` (เขียนได้)
