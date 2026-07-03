# Voice-to-Excel CRL Production Record

ระบบต้นแบบสำหรับพูดหรือพิมพ์คำสั่ง แล้วกรอกข้อมูลลงไฟล์ Excel Production Record-CRL Machine โดยใช้ template.xlsx เป็นไฟล์ต้นฉบับ

## ตัวอย่างคำสั่ง

- เริ่มแถวหนึ่ง
- ออเดอร์ 138100000104
- สเปก 1.20 คูณ 487
- เกรด SPHC
- ความเร็วออก 120
- แรงกลิ้ง F1 500
- ความเข้มข้น 2.0
- อุณหภูมิ 45
- หมายเหตุ เครื่องเดินปกติ
- รายการถัดไป
- ย้อนกลับ

## ไฟล์สำคัญ

- app.py = ระบบหลัก
- index.html = หน้าเว็บ
- style.css = รูปแบบหน้าจอ
- field_mapping.json = จับคู่คำพูดกับช่อง Excel
- template.xlsx = Excel Template ต้นฉบับ
- requirements.txt = รายการไลบรารี
- Procfile = คำสั่งรันบน Cloud
