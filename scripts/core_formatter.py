import sys
import re
import json
import argparse
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import ZipFile

# Prefer the active Python environment. Bundled wheels may target another version.
try:
    import docx
except ModuleNotFoundError as error:
    if error.name != "docx":
        raise
    vendor = Path(__file__).resolve().parents[1] / "vendor" / "python-packages"
    if not vendor.is_dir():
        raise
    sys.path.append(str(vendor))
    import docx
from docx import Document
from docx.shared import Pt, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.parts.numbering import NumberingPart
from docx.text.paragraph import Paragraph

CHAPTER = re.compile(r"^บทที่\s*(\d+)(?!\d)")
NUMBERED_TITLE = re.compile(r"^(\d+(?:\.\d+)*)\.?\s+\S")
REFERENCES = re.compile(r"^(?:เอกสารอ้างอิง|รายการอ้างอิง|บรรณานุกรม|references|bibliography)(?:\s*\([^)]*\))?\s*[:：]?$", re.I)
CAPTION = re.compile(r"^(?:(?:ตาราง|ภาพ|รูป)(?:ที่)?\s*\d+|(?:Table|Figure)\s+\d+)", re.I)
DRAWINGS = {qn("w:drawing"), qn("w:pict"), qn("w:object")}
TEXT_TAGS = {qn(tag) for tag in ("w:t", "w:delText", "w:instrText", "w:delInstrText", "a:t", "m:t", "w:tab", "w:br", "w:cr", "w:p")}

ALIGNMENT_MAP = {
    "LEFT": WD_ALIGN_PARAGRAPH.LEFT,
    "CENTER": WD_ALIGN_PARAGRAPH.CENTER,
    "RIGHT": WD_ALIGN_PARAGRAPH.RIGHT,
    "JUSTIFY": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "THAI_DISTRIBUTE": WD_ALIGN_PARAGRAPH.THAI_JUSTIFY,
}

def set_thai_font(run, font_name="TH Sarabun New", size_pt=16, bold=None):
    original_font = run.font.name
    if original_font and not (original_font.lower().startswith(("th sarabun", "sarabun"))
                              or original_font == font_name):
        return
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
    for theme in ("asciiTheme", "hAnsiTheme", "cstheme"):
        rFonts.attrib.pop(qn("w:" + theme), None)

    complex_size = rPr.find(qn("w:szCs"))
    if complex_size is None:
        complex_size = OxmlElement("w:szCs")
        rPr.find(qn("w:sz")).addnext(complex_size)
    complex_size.set(qn("w:val"), str(int(size_pt * 2)))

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

def inherited_property(paragraph, name):
    """Find a direct or named-style paragraph property."""
    tag = qn("w:" + name)
    properties = paragraph._p.pPr
    if properties is not None and properties.find(tag) is not None:
        return properties.find(tag)
    style = paragraph.style
    while style is not None:
        properties = style.element.pPr
        if properties is not None and properties.find(tag) is not None:
            return properties.find(tag)
        style = style.base_style
    return None


def heading_level(paragraph, text, chapter_number):
    outline = inherited_property(paragraph, "outlineLvl")
    if outline is not None:
        level = int(outline.get(qn("w:val")))
        return level + 1 if level < 9 else None

    # A demonstrated chapter prefix gives 6.1 and 6.1.1 a different hierarchy
    # from a standalone 1.1. Ambiguous local numbers retain their source layout.
    number = NUMBERED_TITLE.match(text)
    if number and chapter_number is not None:
        parts = number[1].split(".")
        if int(parts[0]) == chapter_number and len(parts) >= 2:
            return len(parts) - 1
    if number and inherited_property(paragraph, "numPr") is None:
        runs = [run for run in paragraph.runs if run.text.strip()]
        if runs and all(run.bold is True for run in runs):
            return len(number[1].split("."))
    return None


PAREN_NUMBER = re.compile(r"^([0-9๐-๙]+)\)\s+")
DASH_SUBHEADING = re.compile(r"^[-–—]\s+")
DEEP_NUMBER = re.compile(r"^\d+\.\d+\.\d+\.\d+\.?\s+")


def numbering_series(document, abstract_id=None, start=1):
    try:
        part = document.part.part_related_by(RELATIONSHIP_TYPE.NUMBERING)
    except KeyError:
        part = NumberingPart(PackURI("/word/numbering.xml"), CONTENT_TYPE.WML_NUMBERING,
                             OxmlElement("w:numbering"), document.part.package)
        document.part.relate_to(part, RELATIONSHIP_TYPE.NUMBERING)
    numbering = part.element
    if abstract_id is None:
        abstract_id = 1 + max((int(n.get(qn("w:abstractNumId")))
                               for n in numbering.findall(qn("w:abstractNum"))), default=-1)
        abstract = OxmlElement("w:abstractNum")
        abstract.set(qn("w:abstractNumId"), str(abstract_id))
        level = OxmlElement("w:lvl")
        level.set(qn("w:ilvl"), "0")
        abstract.append(level)
        for tag, value in (("start", "1"), ("numFmt", "decimal"), ("suff", "tab"),
                           ("lvlText", "%1)"), ("lvlJc", "left")):
            prop = OxmlElement("w:" + tag)
            prop.set(qn("w:val"), value)
            level.append(prop)
        first_num = numbering.find(qn("w:num"))
        if first_num is None:
            numbering.append(abstract)
        else:
            first_num.addprevious(abstract)
    series = numbering.add_num(abstract_id)
    if start != 1:
        series.add_lvlOverride(ilvl=0).add_startOverride(start)
    return abstract_id, series


def hide_prefix(paragraph, prefix):
    """Keep legacy text and tabs recoverable while Word displays the new marker."""
    if not prefix:
        return True
    pending = len(prefix)
    spans = []
    for run in paragraph.runs:
        for element in run._r:
            if element.tag == qn("w:rPr"):
                continue
            if element.tag not in {qn("w:t"), qn("w:tab")}:
                return False
            length = len(element.text or "") if element.tag == qn("w:t") else 1
            if length:
                count = min(pending, length)
                spans.append((run, element, count, length))
                pending -= count
            if pending == 0:
                break
        if pending == 0:
            break
    if pending:
        return False
    if all(run.font.hidden and count == length for run, _, count, length in spans):
        return True

    # Process from right to left so the new hidden sibling runs remain in order.
    for run, element, count, length in reversed(spans):
        hidden = OxmlElement("w:r")
        if run._r.rPr is not None:
            hidden.append(deepcopy(run._r.rPr))
        hidden.get_or_add_rPr().get_or_add_vanish().val = True
        fragment = deepcopy(element)
        remaining = list(element.itersiblings())
        if count < length:
            fragment.text, element.text = element.text[:count], element.text[count:]
            for item in (fragment, element):
                item.set(qn("xml:space"), "preserve")
            tail = [element, *remaining]
        else:
            run._r.remove(element)
            tail = remaining
        hidden.append(fragment)
        if tail:
            after = OxmlElement("w:r")
            if run._r.rPr is not None:
                after.append(deepcopy(run._r.rPr))
            for child in tail:
                after.append(child)
            run._r.addnext(after)
        run._r.addnext(hidden)
    return True


def set_nested_indent(paragraph, marker_indent, tab, numbered=False):
    fmt = paragraph.paragraph_format
    hanging = tab // 2 if numbered else 0
    fmt.left_indent = marker_indent + hanging
    fmt.first_line_indent = -hanging
    if hanging:
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(marker_indent + hanging)


def has_drawing(element):
    return element is not None and any(node.tag in DRAWINGS for node in element.iter())


def caption_group(paragraph, text):
    if paragraph.style.style_id != "Caption" and not CAPTION.match(text):
        return ()
    following = paragraph._p.getnext()
    if following is not None and (following.tag == qn("w:tbl") or has_drawing(following)):
        return (paragraph,)
    if following is not None and following.tag == qn("w:p"):
        translation = Paragraph(following, paragraph._parent)
        target = following.getnext()
        if re.fullmatch(r"\([^()]+\)", translation.text.strip()) and target is not None and (
            target.tag == qn("w:tbl") or has_drawing(target)
        ):
            return paragraph, translation
    return ()


def available_width(element, document):
    sections = element.xpath("following-sibling::w:p[w:pPr/w:sectPr][1]/w:pPr/w:sectPr")
    section = sections[0] if sections else document.sections[-1]._sectPr
    return section.page_width - section.left_margin - section.right_margin


def fit_wide_table(table, document):
    grid = table._tbl.tblGrid.gridCol_lst
    total = sum(column.w for column in grid)
    width = available_width(table._tbl, document)
    if not total or total <= width:
        return
    # Keep the column proportions and merged-cell widths while fitting the grid.
    ratio = width / total
    for column in grid:
        column.w = round(column.w * ratio)
    preferred = table._tbl.tblPr.find(qn("w:tblW"))
    if preferred is not None:
        preferred.set(qn("w:type"), "dxa")
        preferred.set(qn("w:w"), str(int(width // 635)))
    for cell_width in table._tbl.iter(qn("w:tcW")):
        if cell_width.get(qn("w:type")) == "dxa":
            value = int(cell_width.get(qn("w:w")))
            cell_width.set(qn("w:w"), str(round(value * ratio)))
    table.autofit = False


def inline_legacy_figure(paragraph, document):
    # Some manually laid-out figures float behind the text and reserve their height
    # using blank paragraphs. Only convert this identifiable arrangement.
    drawings = list(paragraph._p.iter(qn("w:drawing")))
    if len(drawings) != 1:
        return
    anchor = drawings[0].find(qn("wp:anchor"))
    if anchor is None or anchor.get("behindDoc") != "1":
        return
    position = anchor.find(qn("wp:positionV"))
    if position is None or position.get("relativeFrom") != "paragraph" or (
        anchor.find(qn("wp:wrapNone")) is None
    ):
        return
    padding = []
    following = paragraph._p.getnext()
    padding_tags = {qn("w:" + tag) for tag in (
        "p", "pPr", "rPr", "spacing", "ind", "jc", "rFonts", "sz", "szCs",
        "b", "bCs", "lang", "color", "r", "t", "kern", "noProof",
    )}
    while following is not None and following.tag == qn("w:p"):
        if any(node.tag not in padding_tags or (node.text or "").strip() for node in following.iter()):
            break
        padding.append(Paragraph(following, paragraph._parent))
        following = following.getnext()
    if len(padding) < 3:
        return

    anchor.tag = qn("wp:inline")
    for attribute in list(anchor.attrib):
        if not attribute.startswith("{"):
            del anchor.attrib[attribute]
    keep = {qn("wp:" + tag) for tag in ("extent", "effectExtent", "docPr", "cNvGraphicFramePr")}
    keep.add(qn("a:graphic"))
    for child in list(anchor):
        if child.tag not in keep:
            anchor.remove(child)
    width = available_width(paragraph._p, document)
    extent = anchor.find(qn("wp:extent"))
    if int(extent.get("cx")) > width:
        ratio = width / int(extent.get("cx"))
        for item in [extent, *anchor.iter(qn("a:ext"))]:
            if item.get("cx") and item.get("cy"):
                item.set("cx", str(round(int(item.get("cx")) * ratio)))
                item.set("cy", str(round(int(item.get("cy")) * ratio)))
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.left_indent = Cm(0)
    paragraph.paragraph_format.first_line_indent = Cm(0)
    for blank in padding:
        blank.paragraph_format.line_spacing = Pt(1)
        blank.paragraph_format.space_before = Pt(0)
        blank.paragraph_format.space_after = Pt(0)


def package_content(path):
    """Include nested stories, tracked text, field instructions, and embedded files."""
    with ZipFile(path) as package:
        content = {}
        for name in package.namelist():
            if name.endswith(".xml"):
                root = ElementTree.fromstring(package.read(name))
                tokens = []
                for node in root.iter():
                    if node.tag not in TEXT_TAGS or (node.tag == qn("w:tab") and qn("w:pos") in node.attrib):
                        continue
                    if node.tag == qn("w:t") and tokens and tokens[-1][0] == node.tag:
                        tokens[-1] = (node.tag, tokens[-1][1] + (node.text or ""))
                    else:
                        tokens.append((node.tag, "" if node.tag == qn("w:t") and node.text is None else node.text))
                if any(tag not in {qn("w:p"), qn("w:tab"), qn("w:br"), qn("w:cr")} for tag, _ in tokens):
                    content[name] = tokens
            elif not name.endswith((".rels", "/")):
                content[name] = package.read(name)
        return content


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
                issues.append(f"[ตารางที่ {t_idx}] มีจำนวน {len(table.rows)} แถว (อาจข้ามหน้า โปรดตรวจสอบการแบ่งหน้าและการแสดงหัวตารางซ้ำ)")

    return issues

def format_docx(input_path, output_path, pattern_path):
    input_path, output_path, pattern_path = map(
        lambda value: Path(value).resolve(), (input_path, output_path, pattern_path)
    )
    audit_path = output_path.with_name(output_path.stem + "_audit_report.txt")
    if input_path in (output_path, audit_path) or pattern_path in (output_path, audit_path):
        raise ValueError("ไฟล์ผลลัพธ์และรายงานต้องแยกจากไฟล์ต้นฉบับและไฟล์รูปแบบ")

    with open(pattern_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)

    doc = Document(input_path)
    orig_paras, orig_tables = extract_all_text(doc)

    # 1. ตั้งค่าหน้ากระดาษ A4
    margins = cfg.get("margins_cm", {"top": 2.54, "bottom": 2.0, "left": 2.54, "right": 2.0})
    for section in doc.sections:
        landscape = section.page_width > section.page_height
        section.page_width = Cm(29.7 if landscape else 21.0)
        section.page_height = Cm(21.0 if landscape else 29.7)
        section.top_margin = Cm(margins["top"])
        section.bottom_margin = Cm(margins["bottom"])
        section.left_margin = Cm(margins["left"])
        section.right_margin = Cm(margins["right"])

    font_name = cfg.get("font_name", "TH Sarabun New")
    body_size = cfg.get("font_size_body", 16)
    line_spacing = cfg.get("line_spacing", 1.0)
    align_enum = ALIGNMENT_MAP.get(cfg.get("alignment", "LEFT"), WD_ALIGN_PARAGRAPH.LEFT)

    # Preserve front matter, bibliography layout and the source's list hierarchy.
    chapter_number = None
    front_matter = in_references = False
    caption_paragraphs = set()
    use_nested = cfg.get("nested_numbered_headings", False)
    tab_setting = doc.settings.element.find(qn("w:defaultTabStop"))
    tab = Twips(int(tab_setting.get(qn("w:val"))) if tab_setting is not None else 720)
    parent_indent = None
    subheading = False
    abstract_id = series = parent_number = None
    series_start = 1
    for p in doc.paragraphs:
        text = p.text.strip()
        if has_drawing(p._p):
            if not text and cfg.get("fit_page_objects", False):
                inline_legacy_figure(p, doc)
            continue
        if not text:
            continue

        chapter = CHAPTER.match(text)
        if chapter:
            parent_indent, subheading, series = None, False, None
            chapter_number = int(chapter[1])
            front_matter, in_references = True, False
            p.paragraph_format.keep_with_next = True
        if REFERENCES.fullmatch(text):
            parent_indent, subheading, series = None, False, None
            front_matter, in_references = False, True
            p.paragraph_format.keep_with_next = True
            continue
        level = None if chapter or in_references else heading_level(p, text, chapter_number)
        if level is not None:
            front_matter = False
        alignment = inherited_property(p, "jc")
        independently_aligned = alignment is not None and alignment.get(qn("w:val")) in {
            "center", "right", "end"
        }
        if front_matter and not chapter and not independently_aligned and p.style.style_id not in {
            "Title", "Subtitle"
        }:
            front_matter = False

        captions = caption_group(p, text)
        for caption in captions:
            caption.paragraph_format.keep_with_next = True
            caption.paragraph_format.keep_together = True
            caption_paragraphs.add(caption._p)
        if front_matter or p.style.style_id in {"Title", "Subtitle"}:
            continue

        fmt = p.paragraph_format
        fmt.line_spacing = line_spacing
        is_caption = p._p in caption_paragraphs
        is_list = inherited_property(p, "numPr") is not None or (
            p.style.style_id.startswith("List") or NUMBERED_TITLE.match(text)
        )
        if level is not None:
            fmt.keep_with_next = True
            fmt.keep_together = True
            fmt.space_before = Pt(cfg.get("space_before_main_heading_pt", 16) if level == 1 else 6)
            indent_key = {1: "level_main", 2: "level_1_1"}.get(level, "level_1_1_1")
            fmt.left_indent = Cm(cfg.get("indents_cm", {}).get(indent_key, 0))
            fmt.first_line_indent = Cm(0)
        elif not (in_references or is_list or is_caption or independently_aligned):
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(cfg.get("space_after_pt", 0))
            if alignment is None:
                p.alignment = align_enum
            if cfg.get("first_line_indent_cm", 0) > 0 and inherited_property(p, "ind") is None:
                fmt.first_line_indent = Cm(cfg["first_line_indent_cm"])

        if use_nested and not (in_references or is_caption):
            original = p.text
            leading = original[:len(original) - len(original.lstrip())]
            number = NUMBERED_TITLE.match(text)
            parts = len(number[1].split(".")) if number else 0
            native_number = inherited_property(p, "numPr")
            native_number = native_number is not None and bool(
                native_number.numId is not None and native_number.numId.val
            )
            old_dash = DASH_SUBHEADING.match(text)
            typed_child = PAREN_NUMBER.match(text)
            first_text = next((run for run in p.runs if run.text.strip(" \t-–—")), None)
            dashed_label = old_dash and first_text is not None and first_text.bold is True

            if parts == 3 or (not number and level == 3):
                parent_indent = Cm(cfg.get("indents_cm", {}).get("level_1_1_1", 2))
                subheading, series, series_start = False, None, 1
                parent_number = number[1] if number else None
                hide_prefix(p, leading)
                if not native_number:
                    set_nested_indent(p, parent_indent, tab)
            elif parent_indent is not None and (
                typed_child or dashed_label or level == 4
                or (parts == 4 and number[1].rsplit(".", 1)[0] == parent_number)
            ):
                legacy = old_dash if dashed_label else DEEP_NUMBER.match(text) if parts == 4 else None
                if typed_child:
                    hide_prefix(p, leading)
                    set_nested_indent(p, parent_indent + tab, tab, numbered=native_number)
                    series, series_start = None, int(typed_child[1]) + 1
                elif dashed_label and native_number:
                    set_nested_indent(p, parent_indent + tab, tab, numbered=True)
                elif hide_prefix(p, leading + (legacy[0] if legacy else "")):
                    if series is None:
                        abstract_id, series = numbering_series(doc, abstract_id, series_start)
                    num_pr = p._p.get_or_add_pPr().get_or_add_numPr()
                    num_pr.get_or_add_numId().val = series.numId
                    num_pr.get_or_add_ilvl().val = 0
                    set_nested_indent(p, parent_indent + tab, tab, numbered=True)
                subheading = True
                fmt.keep_with_next = True
            elif (level is not None and (not subheading or level <= 3)) or (number and parts <= 2):
                parent_indent, subheading, series = None, False, None
            elif subheading and not independently_aligned:
                hide_prefix(p, leading)
                set_nested_indent(p, parent_indent + 2 * tab, tab, numbered=native_number)

        for run in p.runs:
            if not run.text.strip():
                continue
            prefix = is_caption and cfg.get("table_caption_bold_prefix", False) and bool(
                re.fullmatch(r"(?:ตารางที่|ภาพที่|รูปที่|(?:ตารางที่|ภาพที่|รูปที่)\s*\d+(?:\.\d+)*)",
                             run.text.strip())
            )
            set_thai_font(run, font_name, body_size, bold=True if level is not None or prefix else None)

    # 3. จัดรูปแบบตาราง + Repeat Header Row
    table_size = cfg.get("font_size_table", 15)
    for table in doc.tables:
        if cfg.get("fit_page_objects", False):
            fit_wide_table(table, doc)
        if len(table.rows) > 0:
            set_repeat_table_header(table.rows[0])
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for p in cell.paragraphs:
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)
                    for run in p.runs:
                        if run.text.strip():
                            set_thai_font(run, font_name, table_size)

    # 4. ปรับขนาดสมการคณิตศาสตร์
    if "equation_size_pt" in cfg:
        set_equations_size(doc, cfg["equation_size_pt"])

    # Validate the saved package before making the result available.
    with TemporaryDirectory(dir=output_path.parent) as folder:
        candidate = Path(folder) / output_path.name
        doc.save(candidate)
        new_doc = Document(candidate)
        new_paras, new_tables = extract_all_text(new_doc)
        if (orig_paras, orig_tables) != (new_paras, new_tables) or (
            package_content(input_path) != package_content(candidate)
        ):
            raise ValueError("การตรวจความครบถ้วนล้มเหลว ไฟล์ผลลัพธ์ยังไม่ถูกบันทึก")
        issues = run_audit(new_doc, cfg)
        candidate.replace(output_path)

    total_chars = sum(len(t) for t in new_paras) + sum(len(t) for t in new_tables)
    print(f"จัดหน้าสำเร็จด้วยโปรไฟล์ [{cfg.get('profile_name')}]: {output_path}")
    print(f"ตรวจข้อความตรงกับต้นฉบับ ({len(new_paras)} ย่อหน้า, {len(new_tables)} ช่องตาราง, {total_chars:,} ตัวอักษร)")

    with open(audit_path, 'w', encoding='utf-8') as af:
        if issues:
            af.write("รายการจุดที่ควรตรวจสอบเพิ่มเติม (สคริปต์ไม่ได้แก้ไขอัตโนมัติเพื่อป้องกันข้อมูลเสียหาย):\n\n")
            af.write("\n".join(issues))
        else:
            af.write("ไม่พบข้อผิดพลาดด้านอักขรวิธีตามกฎที่ตั้งไว้\n")
    print(f"📋 สร้างรายงานตรวจสอบจุดแก้ไขแล้ว: {audit_path} (พบ {len(issues)} รายการ)")

if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Thai DOCX Formatter (Zero Content Loss)")
    parser.add_argument("input", help="ไฟล์ .docx ต้นฉบับ")
    parser.add_argument("output", help="ไฟล์ .docx ผลลัพธ์")
    parser.add_argument("--pattern", required=True, help="ไฟล์ .json กำหนดรูปแบบ")
    args = parser.parse_args()
    format_docx(args.input, args.output, args.pattern)
