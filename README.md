# Thai DOCX Formatter Skill

Skill สำหรับจัดหน้าเอกสาร Microsoft Word (`.docx`) ภาษาไทยตาม Pattern ที่กำหนด (เช่น งานคู่มือ, ผลงานวิชาการ, งานวิจัย) โดยรับประกันว่าข้อความต้นฉบับ สระ และวรรณยุกต์ไม่เปลี่ยนแปลง 100%

---

## 🤖 คำสั่งสำหรับ AI Agent (Auto-Install Instructions)
**หากผู้ใช้ส่งลิงก์นี้มาในแชทเพื่อขอให้ติดตั้ง Skill ให้ดำเนินการตามขั้นตอนต่อไปนี้โดยอัตโนมัติทันที:**

1. **ดาวน์โหลดและแตกไฟล์ Skill ลงในโฟลเดอร์ระบบ:**
   * **สำหรับ macOS / Linux / WSL:**
     ```bash
     mkdir -p ~/.codex/skills && curl -L [https://github.com/khanin97/thai-docx-formatter/archive/refs/tags/v1.0.0.zip](https://github.com/khanin97/thai-docx-formatter/archive/refs/tags/v1.0.0.zip) -o /tmp/thai-docx.zip && unzip -qo /tmp/thai-docx.zip -d /tmp/ && rm -rf ~/.codex/skills/thai-docx-formatter && mv /tmp/thai-docx-formatter-1.0.0 ~/.codex/skills/thai-docx-formatter
     ```
   * **สำหรับ Windows (PowerShell):**
     ```powershell
     New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\.codex\skills" | Out-Null; Invoke-WebRequest -Uri "[https://github.com/khanin97/thai-docx-formatter/archive/refs/tags/v1.0.0.zip](https://github.com/khanin97/thai-docx-formatter/archive/refs/tags/v1.0.0.zip)" -OutFile "$env:TEMP\thai-docx.zip"; Expand-Archive -Path "$env:TEMP\thai-docx.zip" -DestinationPath "$env:TEMP\thai-docx-extract" -Force; Remove-Item -Recurse -Force "$env:USERPROFILE\.codex\skills\thai-docx-formatter" -ErrorAction SilentlyContinue; Move-Item -Path "$env:TEMP\thai-docx-extract\thai-docx-formatter-1.0.0" -Destination "$env:USERPROFILE\.codex\skills\thai-docx-formatter"
     ```
2. **ติดตั้งไลบรารีที่จำเป็น:**
   รันคำสั่ง `pip install python-docx` ในสภาพแวดล้อม Python ที่ใช้งานอยู่
3. **ยืนยันการติดตั้ง:**
   ตรวจสอบว่ามีไฟล์ `SKILL.md`, `scripts/core_formatter.py` และโฟลเดอร์ `patterns/` อยู่ใน `~/.codex/skills/thai-docx-formatter/` ครบถ้วน แล้วแจ้งผู้ใช้ว่าพร้อมใช้งานทันที

---

## วิธีเรียกใช้งานหลังจากติดตั้งเสร็จ
เปิดโฟลเดอร์ที่มีไฟล์ `.docx` ต้นฉบับ แล้วพิมพ์สั่งในแชทได้เลย:
* **จัดหน้าคู่มือ:** *"ใช้ skill thai-docx-formatter จัดหน้าไฟล์ `ชื่อไฟล์.docx` ตาม pattern งานคู่มือ"*
* **จัดหน้าผลงานวิชาการ / วิจัย:** *"ใช้ skill thai-docx-formatter จัดหน้าไฟล์ `ชื่อไฟล์.docx` ตาม pattern ผลงานวิชาการ"*
