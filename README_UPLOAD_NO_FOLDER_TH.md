# Voice-to-Excel CRL App แบบไม่ต้องอัปโหลดโฟลเดอร์

เวอร์ชันนี้จัดไฟล์ทั้งหมดไว้หน้าเดียว เพื่อให้ลากไฟล์ขึ้น GitHub ได้ง่าย ไม่ต้องอัปโหลดเป็นโฟลเดอร์

## ไฟล์ที่ต้องมีในหน้าแรกของ Repository

- app.py
- requirements.txt
- Procfile
- runtime.txt
- index.html
- style.css
- field_mapping.json
- template.xlsx
- sample_commands.txt
- README_UPLOAD_NO_FOLDER_TH.md

## วิธีอัปโหลดขึ้น GitHub

1. แตกไฟล์ ZIP
2. เข้าโฟลเดอร์ที่แตกออกมา
3. เลือกไฟล์ทั้งหมดด้านใน ไม่ต้องเลือกโฟลเดอร์แม่
4. ลากไฟล์ทั้งหมดไปหน้า Upload files ของ GitHub
5. กด Commit changes

## วิธี Deploy บน Render

- Build Command: pip install -r requirements.txt
- Start Command: gunicorn app:app

หรือถ้า Render อ่าน Procfile ได้ ระบบจะใช้คำสั่งใน Procfile เอง

## หมายเหตุ

- template.xlsx คือไฟล์ Excel ต้นฉบับที่ระบบใช้เป็นแบบฟอร์ม
- ระบบจะสร้างไฟล์รายงานใหม่ในโฟลเดอร์ generated_files ตอนรันจริง ไม่ต้องอัปโหลดโฟลเดอร์นี้เอง
- ไฟล์ต้นฉบับจะไม่ถูกแก้ไขโดยตรง
