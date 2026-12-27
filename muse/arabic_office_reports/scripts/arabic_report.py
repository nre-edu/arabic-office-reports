"""Arabic RTL official report builder.

Local only: no network, no API calls, no environment or credential reads.
Builds a DOCX on top of an official letterhead template (header/footer
images untouched), then optionally converts to PDF with local LibreOffice.

Usage:
    from arabic_report import ArabicReport
    r = ArabicReport(template_path)          # official portrait/landscape docx
    r.title("عنوان التقرير", "الجهة")
    r.note("نسخة تجريبية — ليست للإصدار الرسمي")
    r.meta_table(["البيان", "التفاصيل"], [["التاريخ", "27 ديسمبر 2026"]])
    r.heading("أولًا: مقدمة")
    r.para("نص عربي مضبوط الطرفين باتجاه من اليمين إلى اليسار.")
    r.bullets(["نقطة أولى", "نقطة ثانية"])
    r.table(["البند", "الاكتمال"], [["مشروع تجريبي", "55%"]])
    r.signature_table()
    r.save("report.docx")
    r.to_pdf("report.docx", "out_dir")       # local libreoffice conversion
"""
import subprocess
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

PURPLE = RGBColor(0x4A, 0x35, 0x5E)
GOLD = RGBColor(0x8A, 0x6D, 0x00)
GREY = RGBColor(0x44, 0x44, 0x44)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BODY_FONT = "Noto Naskh Arabic"
HEAD_FONT = "Noto Kufi Arabic"

# OOXML CT_PPr child order. Viewers may drop alignment/borders when the
# order is wrong, which is how RTL headings end up on the wrong side.
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]


def _fix_ppr_order(p):
    pr = p._p.get_or_add_pPr()

    def key(el):
        tag = el.tag.split("}")[-1]
        return PPR_ORDER.index(tag) if tag in PPR_ORDER else 99

    children = list(pr)
    for c in children:
        pr.remove(c)
    for c in sorted(children, key=key):
        pr.append(c)


def _shade(parent, fill):
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:fill"), fill)
    parent.append(sh)


class ArabicReport:
    def __init__(self, template_path, side_margin_inches=None):
        if template_path is not None:
            from zipfile import ZipFile
            from lxml import etree
            if Path(template_path).suffix.lower() != ".docx":
                raise ValueError("Expected a trusted DOCX template")
            with ZipFile(template_path) as archive:
                files = archive.infolist()
                if len(files) > 1000 or sum(f.file_size for f in files) > 50000000:
                    raise ValueError("Template exceeds size limits")
                for f in files:
                    name = f.filename.lower()
                    if name.endswith("vbaproject.bin") or "/embeddings/" in name:
                        raise ValueError("Unsupported active content")
                    if name.endswith(".rels"):
                        root = etree.fromstring(archive.read(f), etree.XMLParser(resolve_entities=False, no_network=True))
                        if any(r.get("TargetMode", "").lower() == "external" for r in root):
                            raise ValueError("External relationship in template")
        self.doc = Document(template_path)
        for section in self.doc.sections:
            if side_margin_inches is not None:
                section.left_margin = Inches(side_margin_inches)
                section.right_margin = Inches(side_margin_inches)
        s = self.doc.sections[-1]
        self.width = (s.page_width - s.left_margin - s.right_margin) / 914400

    # -- low level -----------------------------------------------------
    def _rtl(self, p, align):
        p.alignment = align
        p._p.get_or_add_pPr().append(OxmlElement("w:bidi"))
        return p

    def _run(self, p, text, size=13, bold=False, color=None, font=BODY_FONT):
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        r.font.name = font
        if color:
            r.font.color.rgb = color
        rPr = r._r.get_or_add_rPr()
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rPr.append(rf)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(attr), font)
        sz = OxmlElement("w:szCs")
        sz.set(qn("w:val"), str(int(size * 2)))
        rPr.append(sz)
        if bold:
            rPr.append(OxmlElement("w:bCs"))
        rPr.append(OxmlElement("w:rtl"))
        return r

    def _para(self, text, size=13, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
              color=None, before=0, after=6, line=1.35, font=BODY_FONT,
              keep_next=False):
        p = self.doc.add_paragraph()
        self._rtl(p, align)
        if align == WD_ALIGN_PARAGRAPH.RIGHT:
            jc = p._p.get_or_add_pPr().find(qn("w:jc"))
            if jc is not None:
                jc.set(qn("w:val"), "start")
        pf = p.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = line
        pf.widow_control = True
        pf.keep_with_next = keep_next
        self._run(p, text, size, bold, color, font)
        return p

    # -- blocks --------------------------------------------------------
    def title(self, text, subtitle=None):
        self._para(text, 18, True, WD_ALIGN_PARAGRAPH.CENTER, PURPLE,
                   before=4, after=4, line=1.3, font=HEAD_FONT, keep_next=True)
        if subtitle:
            self._para(subtitle, 14, True, WD_ALIGN_PARAGRAPH.CENTER, None,
                       after=8, line=1.3, font=HEAD_FONT, keep_next=True)

    def note(self, text):
        p = self._para(text, 12, True, WD_ALIGN_PARAGRAPH.CENTER, GOLD,
                       after=10, line=1.3, font=HEAD_FONT, keep_next=True)
        _shade(p._p.get_or_add_pPr(), "FBF6E3")

    def heading(self, text):
        p = self._para(text, 15, True, WD_ALIGN_PARAGRAPH.RIGHT, PURPLE,
                       before=11, after=6, line=1.25, font=HEAD_FONT,
                       keep_next=True)
        pr = p._p.get_or_add_pPr()
        pbdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "4")
        bottom.set(qn("w:color"), "B7A642")
        pbdr.append(bottom)
        pr.append(pbdr)
        # jc=start is the right side in a bidi paragraph. jc=right is
        # rendered on the left by some Word viewers.
        jc = pr.find(qn("w:jc"))
        if jc is not None:
            jc.set(qn("w:val"), "start")
        _fix_ppr_order(p)
        return p

    def para(self, text, size=13, color=None):
        return self._para(text, size, False, WD_ALIGN_PARAGRAPH.JUSTIFY, color)

    def source_note(self, text):
        return self._para(text, 12, False, WD_ALIGN_PARAGRAPH.JUSTIFY, GREY)

    def bullets(self, items):
        for item in items:
            p = self.doc.add_paragraph()
            self._rtl(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
            pf = p.paragraph_format
            pf.space_after = Pt(4)
            pf.line_spacing = 1.35
            pf.right_indent = Inches(0.3)
            pf.first_line_indent = Inches(-0.18)
            self._run(p, "•  ", 13, True, PURPLE)
            self._run(p, item, 13)

    def _set_cell(self, cell, text, size=12, bold=False, color=None,
                  align=WD_ALIGN_PARAGRAPH.RIGHT, fill=None):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        if fill:
            _shade(cell._tc.get_or_add_tcPr(), fill)
        cell.text = ""
        p = cell.paragraphs[0]
        self._rtl(p, align)
        if align == WD_ALIGN_PARAGRAPH.RIGHT:
            jc = p._p.get_or_add_pPr().find(qn("w:jc"))
            if jc is not None:
                jc.set(qn("w:val"), "start")
        pf = p.paragraph_format
        pf.space_before = Pt(3)
        pf.space_after = Pt(3)
        pf.line_spacing = 1.3
        self._run(p, text, size, bold, color, HEAD_FONT if bold else BODY_FONT)

    def table(self, headers, rows, widths=None, aligns=None):
        rows = list(rows)
        n = len(headers)
        if not n:
            raise ValueError("Missing headers")
        widths = widths or [self.width / n] * n
        aligns = aligns or [WD_ALIGN_PARAGRAPH.CENTER] * n
        aligns = [WD_ALIGN_PARAGRAPH.RIGHT if a == WD_ALIGN_PARAGRAPH.LEFT else a
                  for a in aligns]
        if (len(widths) != n or len(aligns) != n or any(v <= 0 for v in widths)
                or abs(sum(widths) - self.width) > 0.01 or any(len(row) != n for row in rows)):
            raise ValueError("Check column counts and usable page width")
        t = self.doc.add_table(rows=1, cols=n)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        tbl = t._tbl
        tblPr = tbl.tblPr
        tblPr.append(OxmlElement("w:bidiVisual"))
        tbl_w = tblPr.find(qn("w:tblW"))
        if tbl_w is None:
            tbl_w = OxmlElement("w:tblW")
        tbl_w.set(qn("w:w"), str(int(sum(widths) * 1440)))
        tbl_w.set(qn("w:type"), "dxa")
        tblPr.append(tbl_w)
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "6")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "4A355E")
            borders.append(el)
        tblPr.append(borders)
        cell_mar = OxmlElement("w:tblCellMar")
        for edge, val in (("top", 60), ("bottom", 60), ("left", 120),
                          ("right", 120)):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:w"), str(val))
            el.set(qn("w:type"), "dxa")
            cell_mar.append(el)
        tblPr.append(cell_mar)
        grid = tbl.find(qn("w:tblGrid"))
        if grid is not None:
            for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
                gc.set(qn("w:w"), str(int(w * 1440)))
        head_tr_pr = t.rows[0]._tr.get_or_add_trPr()
        head_tr_pr.append(OxmlElement("w:tblHeader"))
        head_tr_pr.append(OxmlElement("w:cantSplit"))
        for i, h in enumerate(headers):
            cell = t.rows[0].cells[i]
            cell.width = Inches(widths[i])
            self._set_cell(cell, h, 12, True, WHITE,
                           WD_ALIGN_PARAGRAPH.CENTER, "4A355E")
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            t.rows[ri + 1]._tr.get_or_add_trPr().append(
                OxmlElement("w:cantSplit"))
            for i, value in enumerate(row):
                cells[i].width = Inches(widths[i])
                self._set_cell(cells[i], str(value), 12, False, None,
                               aligns[i], "F3EFF5" if ri % 2 else None)
        spacer = self.doc.add_paragraph()
        spacer.paragraph_format.space_after = Pt(2)
        self._run(spacer, "", 6)
        return t

    def meta_table(self, headers, rows):
        label_w = 1.7
        return self.table(
            headers, rows,
            widths=[label_w, self.width - label_w],
            aligns=[WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT])

    def signature_table(self, labels=("الإعداد", "المراجعة", "الاعتماد"),
                        values=None):
        values = values or ["غير مذكور — يحتاج استكمالًا"] * len(labels)
        w = self.width / len(labels)
        return self.table(list(labels), [list(values)], widths=[w] * len(labels))

    # -- output --------------------------------------------------------
    def save(self, path):
        for p in self.doc.paragraphs:
            _fix_ppr_order(p)
        for t in self.doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _fix_ppr_order(p)
        harden_rtl(self.doc)
        _harden_orders(self.doc)
        from io import BytesIO
        data = BytesIO()
        self.doc.save(data)
        issues = check_rtl(data)
        if issues:
            raise ValueError("RTL check failed, fix before delivery: "
                             + "; ".join(issues))
        with Path(path).open("xb") as output:
            output.write(data.getbuffer())
        return Path(path)

    @staticmethod
    def to_pdf(docx_path, out_dir):
        """Convert with local LibreOffice only. No network access."""
        import shutil
        from tempfile import TemporaryDirectory
        source = Path(docx_path).resolve(strict=True)
        if source.suffix.lower() != ".docx":
            raise ValueError("Expected a generated DOCX")
        exe = shutil.which("libreoffice") or shutil.which("soffice")
        if not exe:
            raise FileNotFoundError("LibreOffice missing from PATH")
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        target = out_dir / (source.stem + ".pdf")
        with TemporaryDirectory() as tmp:
            folder = Path(tmp).resolve()
            subprocess.run([exe, "-env:UserInstallation=" + (folder / "profile").as_uri(),
                            "--headless", "--convert-to", "pdf", "--outdir",
                            str(folder), str(source)], check=True, timeout=120, capture_output=True)
            pdf = folder / target.name
            with pdf.open("rb") as result:
                if result.read(5) != b"%PDF-":
                    raise ValueError("Invalid conversion output")
                result.seek(0)
                with target.open("xb") as output:
                    shutil.copyfileobj(result, output)
        return target


SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr",
    "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType",
    "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
    "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings",
    "sectPrChange",
]


def _sort_children(parent, order):
    def key(el):
        tag = el.tag.split("}")[-1]
        return order.index(tag) if tag in order else 99
    children = list(parent)
    for c in children:
        parent.remove(c)
    for c in sorted(children, key=key):
        parent.append(c)


def harden_rtl(doc, lang="ar-SA"):
    """Write every RTL layer Word checks, in schema order.

    1 settings themeFontLang bidi, 2 docDefaults lang bidi + bidi +
    jc=start, 3 sectPr bidi before docGrid, 4 table bidiVisual
    (builder), 5 paragraph bidi / run rtl (builder), 6 logical
    alignment start/end instead of left/right everywhere.
    """
    settings = doc.settings.element
    tfl = settings.find(qn("w:themeFontLang"))
    if tfl is None:
        tfl = OxmlElement("w:themeFontLang")
        settings.insert(0, tfl)
    tfl.set(qn("w:bidi"), lang)

    styles = doc.styles.element
    defaults = styles.find(qn("w:docDefaults"))
    if defaults is None:
        defaults = OxmlElement("w:docDefaults")
        styles.insert(0, defaults)
    rpr_default = defaults.find(qn("w:rPrDefault"))
    if rpr_default is None:
        rpr_default = OxmlElement("w:rPrDefault")
        defaults.append(rpr_default)
    rpr = rpr_default.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        rpr_default.append(rpr)
    lang_el = rpr.find(qn("w:lang"))
    if lang_el is None:
        lang_el = OxmlElement("w:lang")
        rpr.append(lang_el)
    lang_el.set(qn("w:bidi"), lang)
    ppr_default = defaults.find(qn("w:pPrDefault"))
    if ppr_default is None:
        ppr_default = OxmlElement("w:pPrDefault")
        defaults.append(ppr_default)
    ppr = ppr_default.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        ppr_default.append(ppr)
    if ppr.find(qn("w:bidi")) is None:
        ppr.append(OxmlElement("w:bidi"))
    ppr.find(qn("w:bidi")).set(qn("w:val"), "1")
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        ppr.append(jc)
    jc.set(qn("w:val"), "start")
    _sort_children(ppr, PPR_ORDER)

    for section in doc.sections:
        sect_pr = section._sectPr
        if sect_pr.find(qn("w:bidi")) is None:
            sect_pr.append(OxmlElement("w:bidi"))
        sect_pr.find(qn("w:bidi")).set(qn("w:val"), "1")
        _sort_children(sect_pr, SECTPR_ORDER)
    return doc


def check_rtl(path):
    """Read a DOCX back and report each RTL layer. Returns list of issues."""
    import zipfile
    from lxml import etree
    issues = []
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        for part in ("word/settings.xml", "word/styles.xml", "word/document.xml"):
            if part not in names:
                issues.append(f"missing part: {part}")
        if issues:
            return issues
        settings = etree.fromstring(z.read("word/settings.xml"))
        if settings.find(".//w:themeFontLang[@w:bidi]", ns) is None:
            issues.append("settings: themeFontLang bidi missing")
        styles = etree.fromstring(z.read("word/styles.xml"))
        if styles.find(".//w:docDefaults//w:lang[@w:bidi]", ns) is None:
            issues.append("styles: docDefaults lang bidi missing")
        if styles.find(".//w:docDefaults//w:pPr/w:bidi", ns) is None:
            issues.append("styles: docDefaults pPr bidi missing")
        document = etree.fromstring(z.read("word/document.xml"))
        for tag, flag in (("p", "pPr/w:bidi"), ("r", "rPr/w:rtl")):
            for i, item in enumerate(document.findall(".//w:" + tag, ns)):
                if not any(t.text for t in item.findall(".//w:t", ns)):
                    continue
                el = item.find("./w:" + flag, ns)
                if el is None or el.get(qn("w:val"), "1") not in ("1", "true", "on"):
                    issues.append(f"{tag} {i}: missing or disabled RTL")
                    break
        for sect in document.findall(".//w:sectPr", ns):
            tags = [c.tag.split("}")[-1] for c in sect]
            if "bidi" not in tags or sect.find(qn("w:bidi")).get(qn("w:val"), "1") not in ("1","true","on"):
                issues.append("sectPr: bidi missing")
            elif "docGrid" in tags and tags.index("bidi") > tags.index("docGrid"):
                issues.append("sectPr: bidi after docGrid")
        for tbl in document.findall(".//w:tbl", ns):
            flag = tbl.find("./w:tblPr/w:bidiVisual", ns)
            if flag is None or flag.get(qn("w:val"), "1") not in ("1","true","on"):
                issues.append("table: bidiVisual missing")
                break
        bad_jc = [e.get(qn("w:val")) for e in document.findall(".//w:jc", ns)
                  if e.get(qn("w:val")) in ("left", "right")]
        if bad_jc:
            issues.append(f"physical jc alignment used: {sorted(set(bad_jc))}")
    return issues


# -- Priority fixes after peer review 2026-12-27 ----------------------
SETTINGS_ORDER = [
    "writeProtection", "view", "zoom", "removePersonalInformation",
    "removeDateAndTime", "doNotDisplayPageBoundaries",
    "printPostScriptOverText", "printFractionalCharacterWidth",
    "printFormsData", "embedSystemFonts", "saveSubsetFonts",
    "saveFormsData", "mirrorMargins", "alignBordersAndEdges",
    "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter",
    "gutterAtTop", "hideSpellingErrors", "hideGrammaticalErrors",
    "activeWritingStyle", "proofState", "formsDesign", "attachedTemplate",
    "linkStyles", "stylePaneFormatFilter", "stylePaneSortMethod",
    "documentType", "documentProtection", "autoFormatOverride",
    "styleLockTheme", "styleLockQFSet", "defaultTabStop",
    "autoHyphenation", "consecutiveHyphenLimit", "hyphenationZone",
    "doNotHyphenateCaps", "showEnvelope", "summaryLength",
    "clickAndTypeStyle", "defaultTableStyle", "evenAndOddHeaders",
    "bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets",
    "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing",
    "displayHorizontalDrawingGridEvery", "displayVerticalDrawingGridEvery",
    "doNotUseMarginsForDrawingGridOrigin", "drawingGridHorizontalOrigin",
    "drawingGridVerticalOrigin", "doNotShadeFormData", "noPunctuationKerning",
    "characterSpacingControl", "printTwoOnOne", "strictFirstAndLastChars",
    "noLineBreaksAfter", "noLineBreaksBefore", "savePreviewPicture",
    "doNotValidateAgainstSchema", "saveInvalidXml", "ignoreMixedContent",
    "alwaysShowPlaceholderText", "doNotDemarcateInvalidXml",
    "saveXmlDataOnly", "useXSLTWhenSaving", "showXMLTags",
    "alwaysMergeEmptyNamespace", "updateFields", "hdrShapeDefaults",
    "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr",
    "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
    "smartTagType", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol",
    "listSeparator", "docId", "discardImageEditingData", "defaultImageDpi",
    "chartTrackingRefBased", "doNotDisplayBackgroundShape",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
]
TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc",
    "hidden", "ins", "del", "trPrChange",
]
TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
]
TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription", "tblPrChange",
]


def _dedupe(parent, tag):
    seen = False
    for el in list(parent):
        if el.tag.split("}")[-1] == tag:
            if seen:
                parent.remove(el)
            seen = True


def _harden_orders(doc):
    settings = doc.settings.element
    _dedupe(settings, "themeFontLang")
    _sort_children(settings, SETTINGS_ORDER)
    for section in doc.sections:
        _dedupe(section._sectPr, "bidi")
        _sort_children(section._sectPr, SECTPR_ORDER)
    for table in doc.tables:
        _dedupe(table._tbl.tblPr, "bidiVisual")
        if table._tbl.tblPr.find(qn("w:bidiVisual")) is None:
            table._tbl.tblPr.append(OxmlElement("w:bidiVisual"))
        _sort_children(table._tbl.tblPr, TBLPR_ORDER)
        for row in table.rows:
            _sort_children(row._tr.get_or_add_trPr(), TRPR_ORDER)
            for cell in row.cells:
                _sort_children(cell._tc.get_or_add_tcPr(), TCPR_ORDER)
    for para in doc.paragraphs:
        for run in para.runs:
            _sort_children(run._r.get_or_add_rPr(), RPR_ORDER)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        _sort_children(run._r.get_or_add_rPr(), RPR_ORDER)
