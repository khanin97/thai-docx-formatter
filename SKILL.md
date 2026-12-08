---
name: thai-docx-formatter
description: จัดหน้าเอกสาร Microsoft Word (.docx) ภาษาไทยตาม Pattern ที่กำหนด (คู่มือ, ผลงานวิชาการ, งานวิจัย, หนังสือราชการ) โดยรับประกันว่าเนื้อหาต้นฉบับไม่เปลี่ยนแปลง 100%
---

# Thai DOCX Formatter Skill

## กฎเหล็กความปลอดภัย (Zero Content Loss Guardrails)
1. **ห้ามแก้ไขข้อความต้นฉบับเด็ดขาด:** ห้ามเขียนทับ `paragraph.text` หรือ `run.text` ห้ามสรุป ย่อความ แก้คำผิด หรือลบข้อความใดๆ ออกจากเอกสาร แก้ไขได้เฉพาะระดับ Properties และ XML Styling เท่านั้น
2. **ห้ามเขียนทับไฟล์ต้นฉบับ:** อ่านไฟล์จากต้นฉบับและบันทึกผลลัพธ์เป็นไฟล์ใหม่เสมอ
3. **บังคับตรวจสอบความครบถ้วน:** ทุกครั้งหลังจัดหน้า สคริปต์ `core_formatter.py` ต้องรัน Integrity Check เพื่อยืนยันว่าข้อความทุกตัวอักษรในย่อหน้าและตารางตรงกับไฟล์ต้นฉบับ 100%

## การเลือก Pattern ตามประเภทงาน (Pattern Routing)
เลือกไฟล์ Config จากโฟลเดอร์ `patterns/` ตามประเภทงานที่ผู้ใช้สั่ง:
- **งานคู่มือ / SOP / แนวทางปฏิบัติ:** ใช้ `patterns/manual.json`
- **ผลงานวิชาการ / งานวิจัย / บทความวิจัย:** ใช้ `patterns/academic_paper.json`
*(หากผู้ใช้มีไฟล์ระเบียบการพิมพ์ใหม่ ให้แปลงเป็นไฟล์ `.json` เพิ่มใน `patterns/` เพื่อเรียกใช้ซ้ำ)*

## วิธีรันคำสั่ง
```bash
python ~/.codex/skills/thai-docx-formatter/scripts/core_formatter.py "<input.docx>" "<output.docx>" --pattern "~/.codex/skills/thai-docx-formatter/patterns/manual.json"
```
