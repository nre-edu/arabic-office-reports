"""Arabic RTL Excel builder.

Local only: no network, no API calls, no environment or credential reads.
Key rules:
- rightToLeft is per sheet view, never workbook level. It IS the mirror,
  so write columns in logical order and never reverse them by hand.
- readingOrder carries direction (2 = RTL, 1 = LTR). Leave horizontal
  alignment general so Arabic sits right and Latin/digits sit left.
- Live formulas, never hand-computed results. Explicit number formats.
- Charts have no mirror flag: reverse category order by hand if charting.

Usage:
    from arabic_xlsx import ArabicWorkbook
    wb = ArabicWorkbook()
    ws = wb.sheet("حالة المشاريع")
    wb.header(ws, ["المشروع", "المنجز", "الإجمالي", "الاكتمال"], widths=[28, 16, 16, 14])
    wb.row(ws, ["مشروع تجريبي", 6, 11, Ratio(2, 3)],
           formats=[None, "0", "0", "0%"])
    wb.save("report.xlsx")
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PURPLE = "4A355E"
LIGHT = "F3EFF5"
GOLD_LINE = "B7A642"
FONT = "Calibri"


def _is_arabic(text):
    return any("\u0600" <= ch <= "\u06ff" for ch in str(text))


from dataclasses import dataclass


@dataclass(frozen=True)
class Ratio:
    """One-based column numbers of counts in the current row."""
    numerator: int
    denominator: int

    def __post_init__(self):
        if (type(self.numerator) is not int or type(self.denominator) is not int
                or not 1 <= self.numerator <= 16384 or not 1 <= self.denominator <= 16384):
            raise ValueError("Invalid column index")


def _write(ws, row, column, value):
    cell = ws.cell(row=row, column=column)
    if isinstance(value, Ratio):
        a = get_column_letter(value.numerator) + str(row)
        b = get_column_letter(value.denominator) + str(row)
        cell.value = f'=IF({b}=0,"",{a}/{b})'
        cell.number_format = "0%"
    elif isinstance(value, str):
        if len(value) > 32767:
            raise ValueError("Text too long")
        cell.value = value
        cell.data_type = "s"
    else:
        cell.value = value
    return cell


class ArabicWorkbook:
    def __init__(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self._next = {}

    def sheet(self, title, landscape=False):
        ws = self.wb.create_sheet(title)
        ws.sheet_view.rightToLeft = True
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape" if landscape else "portrait"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_options.horizontalCentered = True
        return ws

    def header(self, ws, titles, widths=None, row=1):
        thin = Side(style="thin", color=PURPLE)
        for col, title in enumerate(titles, start=1):
            cell = _write(ws, row, col, str(title))
            cell.font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=PURPLE)
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True, readingOrder=2)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if widths:
                ws.column_dimensions[get_column_letter(col)].width = widths[col - 1]
        ws.row_dimensions[row].height = 24
        ws.freeze_panes = f"A{row + 1}"
        ws.auto_filter.ref = (
            f"A{row}:{get_column_letter(len(titles))}{row}")
        ws.print_title_rows = f"{row}:{row}"
        self._next[ws.title] = row + 1
        return row + 1

    def row(self, ws, values, formats=None, bold_first=False):
        if not ws.auto_filter.ref or len(values) != ws.max_column or (formats and len(formats) != len(values)):
            raise ValueError("Header and data widths must match")
        for value in values:
            if isinstance(value, Ratio):
                for index in (value.numerator, value.denominator):
                    if index > len(values) or type(values[index-1]) is not int or not 0 <= values[index-1] < 10**15:
                        raise ValueError("Expected count in referenced column")
            if isinstance(value, str) and len(value) > 32767:
                raise ValueError("Text too long")
        r = self._next[ws.title]
        self._next[ws.title] = r + 1
        thin = Side(style="thin", color=PURPLE)
        fill = PatternFill("solid", fgColor=LIGHT) if r % 2 == 1 else None
        for col, value in enumerate(values, start=1):
            cell = _write(ws, r, col, value)
            cell.font = Font(name=FONT, size=12,
                             bold=bool(bold_first and col == 1))
            cell.alignment = Alignment(
                vertical="center", wrap_text=True,
                readingOrder=2 if _is_arabic(value) else 1)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if fill:
                cell.fill = fill
            if formats and formats[col - 1]:
                cell.number_format = formats[col - 1]
        ws.auto_filter.ref = ws.auto_filter.ref.split(":")[0] + ":" + get_column_letter(len(values)) + str(r)
        return r

    def note(self, ws, text, span=4):
        r = self._next.get(ws.title, ws.max_row + 1) + 1
        self._next[ws.title] = r + 1
        ws.merge_cells(start_row=r, start_column=1,
                       end_row=r, end_column=span)
        cell = _write(ws, r, 1, str(text))
        cell.font = Font(name=FONT, size=11, italic=True, color="444444")
        cell.alignment = Alignment(vertical="center", wrap_text=True,
                                   readingOrder=2)
        ws.row_dimensions[r].height = 36
        return r

    def save(self, path):
        from io import BytesIO
        data = BytesIO()
        self.wb.save(data)
        if check_xlsx(data):
            raise ValueError("Workbook check failed")
        with Path(path).open("xb") as output:
            output.write(data.getbuffer())
        return Path(path)


def check_xlsx(path):
    """Check direction and stored errors. Does not evaluate formulas."""
    from openpyxl import load_workbook
    issues = []
    wb = load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        if not ws.sheet_view.rightToLeft:
            issues.append("Missing RTL")
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "e":
                    issues.append(f"Stored error at {cell.coordinate}")
    wb.close()
    return issues

