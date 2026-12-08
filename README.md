---
name: thai-docx-formatter
description: จัดหน้าเอกสาร Microsoft Word (.docx) ภาษาไทยตาม Pattern ที่กำหนด (คู่มือ, ผลงานวิชาการ, งานวิจัย, หนังสือราชการ) โดยรับประกันว่าเนื้อหาต้นฉบับไม่เปลี่ยนแปลง 100%
---

# Thai DOCX Formatter Skill

## กฎเหล็กความปลอดภัย (Zero Content Loss Guardrails)
1. **ห้ามแก้ไขข้อความต้นฉบับเด็ดขาด:** ห้ามเขียนทับ `paragraph.text` หรือ `run.text` ห้ามสรุป ย่อความ แก้คำผิด หรือลบข้อความใดๆ ออกจากเอกสาร แก้ไขได้เฉพาะระดับ Properties และ XML Styling เท่านั้น
2. **ห้ามเขียนทับไฟล์ต้นฉบับ:** บันทึกผลลัพธ์เป็นไฟล์ใหม่เสมอ
3. **บังคับตรวจสอบความครบถ้วน:** ทุกครั้งหลังจัดหน้า สคริปต์ `core_formatter.py` ต้องรัน Integrity Check เพื่อยืนยันว่าข้อความทุกตัวอักษรในย่อหน้าและตารางตรงกับไฟล์ต้นฉบับ 100%

## การเลือก Pattern ตามประเภทงาน (Pattern Routing)
- **งานคู่มือ / SOP / แนวทางปฏิบัติ:** ใช้ `patterns/manual.json`
- **ผลงานวิชาการ / งานวิจัย / บทความวิจัย:** ใช้ `patterns/academic_paper.json`

## วิธีรันคำสั่ง
ให้ค้นหาโฟลเดอร์ที่เก็บสกิลนี้ (`thai-docx-formatter`) แล้วรันคำสั่งจากโฟลเดอร์นั้นโดยใช้ Relative Path:
```bash
python scripts/core_formatter.py "<input.docx>" "<output.docx>" --pattern "patterns/manual.json"
