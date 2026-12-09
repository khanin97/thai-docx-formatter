import tempfile
import unittest
from pathlib import Path
from sys import path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Twips

REPO = Path(__file__).resolve().parents[1]
path.insert(0, str(REPO / "scripts"))
from core_formatter import format_docx, package_content


class FormatterTest(unittest.TestCase):
    def setUp(self):
        self.scratch = tempfile.TemporaryDirectory()
        self.addCleanup(self.scratch.cleanup)
        self.source = Path(self.scratch.name) / "source.docx"
        self.output = Path(self.scratch.name) / "output.docx"

    def format(self, pattern="manual"):
        format_docx(self.source, self.output, REPO / "patterns" / (pattern + ".json"))
        return Document(self.output)

    def test_preserves_front_matter_and_reference_alignment(self):
        document = Document()
        for text, align in [
            ("บทที่ ๖", WD_ALIGN_PARAGRAPH.CENTER),
            ("ชื่อบท", WD_ALIGN_PARAGRAPH.CENTER),
            ("ผู้เขียน", WD_ALIGN_PARAGRAPH.RIGHT),
        ]:
            paragraph = document.add_paragraph(text)
            paragraph.alignment = align
            paragraph.runs[0].font.size = Pt(20)
        document.add_paragraph("๖.๑ หัวข้อหลัก")
        document.add_paragraph("๖.๑.๑ หัวข้อย่อย")
        document.add_paragraph("เอกสารอ้างอิง (References)")
        reference = document.add_paragraph("1. รายการอ้างอิง")
        reference.paragraph_format.left_indent = Cm(0.8)
        reference.paragraph_format.first_line_indent = Cm(-0.4)
        document.sections[0].header.paragraphs[0].text = "หัวกระดาษ"
        document.save(self.source)

        original_reference = Document(self.source).paragraphs[6].paragraph_format
        paras = self.format().paragraphs
        self.assertEqual([p.alignment for p in paras[:3]], [
            WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT
        ])
        self.assertTrue(paras[3].runs[0].bold)
        self.assertEqual(paras[3].paragraph_format.left_indent, Cm(0))
        self.assertGreater(paras[4].paragraph_format.left_indent, Cm(0))
        self.assertTrue(paras[3].paragraph_format.keep_with_next)
        self.assertEqual(paras[6].paragraph_format.left_indent, original_reference.left_indent)
        self.assertEqual(paras[6].paragraph_format.first_line_indent, original_reference.first_line_indent)
        self.assertEqual(paras[6].runs[0].bold, None)
        self.assertEqual(package_content(self.source), package_content(self.output))

    def test_caption_and_translation_stay_with_table(self):
        document = Document()
        document.add_paragraph("ตารางที่ 6.7 ตัวอย่าง")
        document.add_paragraph("(Example table)")
        table = document.add_table(rows=2, cols=2)
        for column in table.columns:
            column.width = Cm(9.5)
        table.cell(0, 0).text = "รายการ"
        table.cell(1, 0).text = "ตัวอย่าง"
        document.save(self.source)

        result = self.format()
        self.assertTrue(all(p.paragraph_format.keep_with_next for p in result.paragraphs))
        result_table = result.tables[0]
        self.assertLessEqual(sum(c.width for c in result_table.columns), Cm(16.47))
        run = result_table.cell(1, 0).paragraphs[0].runs[0]
        self.assertEqual(run._r.rPr.find(qn("w:szCs")).get(qn("w:val")), "30")

    def test_academic_profile_and_emphasis(self):
        document = Document()
        body = document.add_paragraph()
        body.add_run("เนื้อหา").italic = True
        body.add_run("✓").font.name = "Segoe UI Symbol"
        document.save(self.source)

        paragraph = self.format("academic_paper").paragraphs[0]
        self.assertEqual(paragraph.alignment, WD_ALIGN_PARAGRAPH.THAI_JUSTIFY)
        self.assertTrue(paragraph.runs[0].italic)
        self.assertEqual(paragraph.runs[1].font.name, "Segoe UI Symbol")

    def test_number_and_indent_subheadings_under_a_three_part_heading(self):
        document = Document()
        title = document.add_paragraph()
        title.add_run("\t2.1.2 ความชื้น").bold = True
        first = document.add_paragraph()
        first.add_run("\t- แหล่งกำเนิด").bold = True
        bullet = document.add_paragraph("แหล่งที่หนึ่ง")
        # Native Word numbering, even when the paragraph style is Normal.
        num = bullet._p.get_or_add_pPr().get_or_add_numPr()
        num.get_or_add_numId().val = 1
        num.get_or_add_ilvl().val = 0
        second = document.add_paragraph()
        second.add_run("- ผลกระทบ").bold = True
        document.add_paragraph("รายละเอียด")
        document.add_paragraph("2.1.3 หัวข้อถัดไป")
        document.add_paragraph("1) หัวข้อที่พิมพ์เลขไว้")
        document.add_paragraph("รายละเอียดเพิ่ม")
        document.add_paragraph("2.2 หัวข้อใหม่")
        document.add_paragraph("เนื้อหาปกติ")
        document.save(self.source)

        formatted = self.format()
        self.assertEqual([p.text for p in document.paragraphs], [p.text for p in formatted.paragraphs])
        title, first, bullet, second, body, next_title, typed, more, _, ordinary = formatted.paragraphs

        def marker(p):
            fmt = p.paragraph_format
            return fmt.left_indent + (fmt.first_line_indent or 0)

        tab = Twips(int(formatted.settings.element.find(qn("w:defaultTabStop")).get(qn("w:val"))))
        self.assertLessEqual(abs(marker(first) - marker(title) - tab), Twips(1))
        self.assertLessEqual(abs(marker(bullet) - marker(first) - tab), Twips(1))
        self.assertLessEqual(abs(marker(body) - marker(second) - tab), Twips(1))
        self.assertLessEqual(abs(marker(typed) - marker(next_title) - tab), Twips(1))
        self.assertLessEqual(abs(marker(more) - marker(typed) - tab), Twips(1))
        self.assertIsNone(ordinary.paragraph_format.left_indent)
        self.assertEqual(first._p.pPr.numPr.numId.val, second._p.pPr.numPr.numId.val)
        self.assertEqual(bullet._p.pPr.numPr.numId.val, 1)
        self.assertEqual("".join(r.text for r in first.runs if r.font.hidden), "\t- ")
        self.assertEqual(package_content(self.source), package_content(self.output))

    def test_heading_styles_and_typed_number_share_visible_sequence(self):
        document = Document()
        document.add_heading("1.1.1 หัวข้อแม่", level=3)
        document.add_paragraph("1) หัวข้อที่พิมพ์เลขไว้")
        document.add_heading("หัวข้อจากสไตล์ Word", level=4)
        document.add_heading("หัวข้อในรายละเอียด", level=5)
        document.add_paragraph("1.1.1.3 หัวข้อที่พิมพ์เลขสี่ชุด")
        document.save(self.source)
        result = self.format()
        _, _, styled, detail, typed_four = result.paragraphs

        series_id = styled._p.pPr.numPr.numId.val
        self.assertEqual(series_id, typed_four._p.pPr.numPr.numId.val)
        numbering = result.part.numbering_part.element
        series = numbering.find(f"{{{numbering.nsmap['w']}}}num[@w:numId='{series_id}']", numbering.nsmap)
        self.assertEqual(series.find(".//w:startOverride", numbering.nsmap).get(qn("w:val")), "2")
        self.assertGreater(detail.paragraph_format.left_indent, styled.paragraph_format.left_indent)
        self.assertEqual("".join(r.text for r in typed_four.runs if r.font.hidden), "1.1.1.3 ")
        self.assertEqual(package_content(self.source), package_content(self.output))

    def test_rejects_same_path(self):
        Document().save(self.source)
        original = self.source.read_bytes()
        with self.assertRaises(ValueError):
            format_docx(self.source, self.source, REPO / "patterns" / "manual.json")
        self.assertEqual(self.source.read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
