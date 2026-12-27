"""Run offline with python -I -B tests/test_reports.py."""
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from docx import Document
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from openpyxl import load_workbook

root = Path(__file__).resolve().parents[1]
variants = {"claude": "claude/arabic-office-reports", "codex": "codex/arabic-office-reports", "muse": "muse/arabic_office_reports"}
variant = sys.argv.pop(1) if len(sys.argv) > 1 and sys.argv[1] in variants else "codex"
sys.path.insert(0, str(root / variants[variant] / "scripts"))
from arabic_report import ArabicReport, check_rtl
from arabic_xlsx import ArabicWorkbook, Ratio, check_xlsx


class Tests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.out = self.folder / "draft.docx"

    def test_template(self):
        template = self.folder / "template.docx"
        d = Document()
        section = d.sections[0]
        section.header.paragraphs[0].text = "تجربة"
        section.footer.paragraphs[0].text = "للتدريب"
        d.save(template)
        original = template.read_bytes()
        r = ArabicReport(template)
        r.title("تقرير تجريبي")
        r.heading("النتائج")
        r.para("اكتمل 9/10 من المهام ضمن DEMO 101.")
        r.bullets(["نقطة واحدة"])
        r.table(["البند", "النسبة"], [["تجريبي", "90%"]])
        r.save(self.out)
        self.assertEqual(check_rtl(self.out), [])
        saved = Document(self.out)
        self.assertEqual(saved.sections[0].header.paragraphs[0].text, "تجربة")
        self.assertEqual(saved.sections[0].footer.paragraphs[0].text, "للتدريب")
        self.assertEqual(saved.sections[0].left_margin, section.left_margin)
        with self.assertRaises(FileExistsError):
            r.save(template)
        self.assertEqual(original, template.read_bytes())

    def test_direction(self):
        r = ArabicReport(None)
        r.para("تجربة")
        r.save(self.out)
        d = Document(self.out)
        d.paragraphs[0].runs[0]._r.rPr.find(qn("w:rtl")).set(qn("w:val"), "0")
        d.save(self.out)
        self.assertTrue(check_rtl(self.out))

    def test_external(self):
        d = Document()
        d.part.relate_to("https://example.invalid/", RT.HYPERLINK, is_external=True)
        d.save(self.out)
        with self.assertRaises(ValueError):
            ArabicReport(self.out)

    def test_missing_pdf(self):
        ArabicReport(None).save(self.out)
        with patch("shutil.which", return_value="soffice"), patch("subprocess.run"):
            with self.assertRaises(FileNotFoundError):
                ArabicReport.to_pdf(self.out, self.folder)
        self.assertFalse(self.out.with_suffix(".pdf").exists())

    def test_excel(self):
        b = ArabicWorkbook()
        s = b.sheet("المهام")
        b.header(s, ["=1+1", "المنجز", "العدد", "النسبة"])
        b.row(s, ["=2+2", 9, 10, Ratio(2, 3)])
        b.row(s, ["#تجربة", 0, 0, Ratio(2, 3)])
        b.note(s, "=3+3")
        path = b.save(self.folder / "test.xlsx")
        self.assertEqual(check_xlsx(path), [])
        sheet = load_workbook(path).active
        self.assertEqual(sheet.auto_filter.ref, "A1:D3")
        for address in ("A1", "A2", "A5"):
            self.assertEqual(sheet[address].data_type, "s")
        self.assertEqual(sheet["D2"].value, '=IF(C2=0,"",B2/C2)')
        self.assertEqual(sheet["D3"].number_format, "0%")
        with self.assertRaises(FileExistsError):
            b.save(path)

    def test_reject(self):
        b = ArabicWorkbook()
        s = b.sheet("بيانات")
        b.header(s, ["عدد", "نسبة"])
        with self.assertRaises(ValueError):
            b.row(s, [5, Ratio(1, 2)])
        self.assertEqual(s.max_row, 1)
        s.sheet_view.rightToLeft = False
        path = self.folder / "bad.xlsx"
        with self.assertRaises(ValueError):
            b.save(path)
        self.assertFalse(path.exists())


if __name__ == "__main__":
    unittest.main()
