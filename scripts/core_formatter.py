import sys
import re
import json
import argparse
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ALIGNMENT_MAP = {
    "LEFT": WD_ALIGN_PARAGRAPH.LEFT,
    "CENTER": WD_ALIGN_PARAGRAPH.CENTER,
    "RIGHT": WD_ALIGN_PARAGRAPH.RIGHT,
    "JUSTIFY": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "THAI_DISTRIBUTE": WD_ALIGN_PARAGRAPH.THAI_DISTRIBUTE,
}

def set_thai_font(run, font_name="TH Sarabun New", size_pt=16, bold=None):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:cs'), font_name)

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn('w:tblHeader')) is None:
        tblHeader = OxmlElement('w:tblHeader')
        trPr.append(tblHeader)

def set_equations_size(doc, size_pt=11):
    sz_val = str(int(size_pt * 2))
    for omath in doc.element.body.iter(qn('m:oMath')):
        for r in omath.iter(qn('m:r')):
            rPr = r.find(qn('w:rPr'))
            if rPr is None:
                rPr = OxmlElement('w:rPr')
                r.insert(0, rPr)
            for tag in ('w:sz', 'w:szCs'):
                el = rPr.find(qn(tag))
                if el is None:
                    el = OxmlElement(tag)
                    rPr.append(el)
                el.set(qn('w:val'), sz_val)

def extract_all_text(doc):
    paragraphs_text = [p.text for p in doc.paragraphs]
    tables_text = []
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                tables_text.append(cell.text)
    return paragraphs_text, tables_text

def detect_indent_and_style(text, cfg):
    s = text.lstrip()
    indents = cfg.get("indents_cm", {})
    
    # หัวข้อหลัก เช่น 1. หรือ 2.
    if re.match(r'^\d+\.\s+', s):
        return indents.get("level_main", 0.0), True, True
    # ระดับ 1.1.1
    if re.match(r'^\d+\.\d+\.\d+\s+', s):
        return indents.get("level_1_1_1", 2.0), False, False
    # ระดับ 1.1
    if re.match(r'^\d+\.\d+\s+', s):
        return indents.get("level_1_1", 1.0), True, False
    # ระดับ 1.1)
    if re.match(r'^\d+\.\d+\)\s+', s):
        return indents.get("level_1_1_paren", 3.0), False, False
    # ระดับ 1)
    if re.match(r'^\d+\)\s+', s):
        return indents.get("level_1_paren", 2.0), False, False
    # ระดับ (1)
    if re.match(r'^\(\d+\)\s+', s):
        return indents.get("level_paren_1", 4.0), False, False
    # ระดับขีด -
    if re.match(r'^[-–•]\s+', s):
        return indents.get("level_dash", 5.0), False, False
    
    return None, None, False

def run_audit(doc, cfg):
    rules = cfg.get("audit_rules", [])
    issues = []
    
    for idx, p in enumerate(doc.paragraphs, 1):
        txt = p.text
        if not txt.strip():
            continue
        if "thai_numerals" in rules and re.search(r'[๐-๙]', txt):
            issues.append(f"[ย่อหน้าที่ {idx}] พบเลขไทย (ควรเปลี่ยนเป็นเลขอารบิก): {txt[:50]}...")
        if "thai_comma" in rules and re.search(r'[ก-๙]\s*,\s*[ก-๙]', txt):
            issues.append(f"[ย่อหน้าที่ {idx}] พบเครื่องหมายจุลภาค (,) ในภาษาไทย: {txt[:50]}...")
        if "maiyamok_spacing" in rules and re.search(r'(\Sๆ|ๆ[^\s\)\]\"”])', txt):
            issues.append(f"[ย่อหน้าที่ {idx}] ไม้ยมก (ๆ) ไม่ได้เว้นวรรคหน้า-หลัง 1 เคาะ: {txt[:50]}...")

    if "multipage_table" in rules:
        for t_idx, table in enumerate(doc.tables, 1):
            if len(table.rows) > 15:
                issues.append(f"[ตารางที่ {t_idx}] มีจำนวน {len(table.rows)} แถว (อาจข้ามหน้า โปรดตรวจสอบและเติมคำว่า '(ต่อ)' ที่หัวตารางหน้าถัดไป)")

    return issues

def format_docx(input_path, output_path, pattern_path):
    with open(pattern_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)

    doc = Document(input_path)
    orig_paras, orig_tables = extract_all_text(doc)

    # 1. ตั้งค่าหน้ากระดาษ A4
    margins = cfg.get("margins_cm", {"top": 2.54, "bottom": 2.0, "left": 2.54, "right": 2.0})
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(margins["top"])
        section.bottom_margin = Cm(margins["bottom"])
        section.left_margin = Cm(margins["left"])
        section.right_margin = Cm(margins["right"])

    font_name = cfg.get("font_name", "TH Sarabun New")
    body_size = cfg.get("font_size_body", 16)
    line_spacing = cfg.get("line_spacing", 1.0)
    align_enum = ALIGNMENT_MAP.get(cfg.get("alignment", "LEFT"), WD_ALIGN_PARAGRAPH.LEFT)

    # 2. จัดรูปแบบย่อหน้า
    for p in doc.paragraphs:
        p.paragraph_format.line_spacing = line_spacing
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(cfg.get("space_after_pt", 0))
        p.alignment = align_enum

        indent_cm, force_bold, is_main_heading = detect_indent_and_style(p.text, cfg)
        if is_main_heading:
            p.paragraph_format.space_before = Pt(cfg.get("space_before_main_heading_pt", 16))
        if indent_cm is not None:
            p.paragraph_format.left_indent = Cm(indent_cm)
            p.paragraph_format.first_line_indent = Cm(0)
        elif cfg.get("first_line_indent_cm", 0) > 0 and p.text.strip():
            p.paragraph_format.first_line_indent = Cm(cfg["first_line_indent_cm"])

        # จัดการหัวข้อ ตารางที่ / ภาพที่
        is_caption = bool(re.match(r'^(ตารางที่|ภาพที่)\s+\d+', p.text.lstrip()))
        for r_idx, run in enumerate(p.runs):
            if is_caption and cfg.get("table_caption_bold_prefix", False):
                is_prefix = bool(re.match(r'^(ตารางที่|ภาพที่|\d+(\.\d+)*)\s*$', run.text.strip()))
                set_thai_font(run, font_name, body_size, bold=is_prefix if r_idx <= 1 else False)
            else:
                set_thai_font(run, font_name, body_size, bold=force_bold if force_bold is not None else run.bold)

    # 3. จัดรูปแบบตาราง + Repeat Header Row
    table_size = cfg.get("font_size_table", 15)
    for table in doc.tables:
        if len(table.rows) > 0:
            set_repeat_table_header(table.rows[0])
        for row_idx, row in enumerate(table.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)
                    for run in p.runs:
                        set_thai_font(run, font_name, table_size, bold=True if row_idx == 0 else run.bold)

    # 4. ปรับขนาดสมการคณิตศาสตร์
    if "equation_size_pt" in cfg:
        set_equations_size(doc, cfg["equation_size_pt"])

    doc.save(output_path)

    # 5. Integrity Check 100%
    new_doc = Document(output_path)
    new_paras, new_tables = extract_all_text(new_doc)
    assert orig_paras == new_paras, "ERROR: เนื้อหาในย่อหน้าเปลี่ยนแปลง!"
    assert orig_tables == new_tables, "ERROR: เนื้อหาในตารางเปลี่ยนแปลง!"

    total_chars = sum(len(t) for t in new_paras) + sum(len(t) for t in new_tables)
    print(f"✅ จัดหน้าสำเร็จด้วยโปรไฟล์ [{cfg.get('profile_name')}]: {output_path}")
    print(f"🔒 ยืนยันข้อมูลครบถ้วน 100% ({len(new_paras)} ย่อหน้า, {len(new_tables)} ช่องตาราง, {total_chars:,} ตัวอักษร)")

    # 6. Audit Report
    issues = run_audit(new_doc, cfg)
    audit_path = str(Path(output_path).with_suffix('')) + "_audit_report.txt"
    with open(audit_path, 'w', encoding='utf-8') as af:
        if issues:
            af.write("รายการจุดที่ควรตรวจสอบเพิ่มเติม (สคริปต์ไม่ได้แก้ไขอัตโนมัติเพื่อป้องกันข้อมูลเสียหาย):\n\n")
            af.write("\n".join(issues))
        else:
            af.write("ไม่พบข้อผิดพลาดด้านอักขรวิธีตามกฎที่ตั้งไว้\n")
    print(f"📋 สร้างรายงานตรวจสอบจุดแก้ไขแล้ว: {audit_path} (พบ {len(issues)} รายการ)")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Thai DOCX Formatter (Zero Content Loss)")
    parser.add_argument("input", help="ไฟล์ .docx ต้นฉบับ")
    parser.add_argument("output", help="ไฟล์ .docx ผลลัพธ์")
    parser.add_argument("--pattern", required=True, help="ไฟล์ .json กำหนดรูปแบบ")
    args = parser.parse_args()
    format_docx(args.input, args.output, args.pattern)
