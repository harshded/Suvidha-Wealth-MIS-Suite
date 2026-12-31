"""Lightweight, dependency-free OOXML (.xlsx) workbook writer.

Generates spec-compliant Microsoft Excel (.xlsx) files with:
- Multiple worksheets with frozen headers, AutoFilter, optional hidden gridlines, and custom row heights/column widths
- Live Excel formulas (SUMIFS, COUNTIFS, AVERAGEIFS, INDEX/MATCH, RANK, SUMPRODUCT, IF, IFERROR, TODAY, TEXT)
- Indian Rupee (INR) currency, percentage, decimal, and Excel serial date formats
- Executive dashboard styles (dark navy banner, KPI cards with 1-line explanations, wrapped commentary callouts)
- Red / Amber / Green conditional formatting rules
- Multiple native Excel charts per sheet (clustered column, horizontal bar, pie, doughnut, line)
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape, quoteattr
import zipfile

# Style index constants matching xl/styles.xml cellXfs (0..31)
STYLE_NORMAL = 0
STYLE_HEADER = 1
STYLE_TITLE = 2
STYLE_SUBTITLE = 3
STYLE_SECTION = 4
STYLE_TEXT = 5
STYLE_INT = 6
STYLE_INR = 7
STYLE_PCT = 8
STYLE_DEC = 9
STYLE_DATE = 10
STYLE_TOTAL_LABEL = 11
STYLE_TOTAL_INT = 12
STYLE_TOTAL_INR = 13
STYLE_TOTAL_PCT = 14
STYLE_TOTAL_DEC = 15
STYLE_RED = 16
STYLE_AMBER = 17
STYLE_GREEN = 18
# Executive Dashboard styles
STYLE_META_LABEL = 19
STYLE_META_DATE = 20
STYLE_KPI_LABEL = 21
STYLE_KPI_VAL_INT = 22
STYLE_KPI_VAL_INR = 23
STYLE_KPI_VAL_PCT = 24
STYLE_KPI_VAL_DEC = 25
STYLE_KPI_VAL_TEXT = 26
STYLE_KPI_DESC = 27
STYLE_CALLOUT_LABEL = 28
STYLE_CALLOUT_TEXT = 29
STYLE_ACTION_TEXT = 30
STYLE_TEXT_WRAP = 31

DXF_RED = 0
DXF_AMBER = 1
DXF_GREEN = 2

EXCEL_EPOCH = date(1899, 12, 30)


def col_letter(col_idx: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    letters = []
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def to_excel_date(value: Any) -> Optional[int]:
    """Convert ISO date string or date object into Excel serial date number."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        d = value.date()
    elif isinstance(value, date):
        d = value
    else:
        s = str(value).strip()
        if not s:
            return None
        d = date.fromisoformat(s[:10])
    return (d - EXCEL_EPOCH).days


@dataclass
class CellSpec:
    value: Any = None
    formula: Optional[str] = None
    style: int = STYLE_NORMAL
    is_date: bool = False


@dataclass
class ChartSpec:
    title: str
    sheet_name: str
    cat_range: str                     # e.g. "$A$11:$A$13"
    val_series: List[Tuple[str, str]]  # list of (series_title, "$B$11:$B$13")
    from_col: int = 0                  # 0-based anchor column
    from_row: int = 15                 # 0-based anchor row
    to_col: int = 4
    to_row: int = 31
    chart_type: str = "col"            # "col" | "bar" | "pie" | "doughnut" | "line"
    bar_dir: Optional[str] = None      # legacy alias for chart_type ("col" or "bar")

    def resolved_type(self) -> str:
        if self.bar_dir in ("col", "bar") and self.chart_type == "col":
            return self.bar_dir
        return self.chart_type


@dataclass
class CondFormatRule:
    sqref: str              # e.g. "H11:H14"
    operator: str           # "containsText" | "greaterThan" | "lessThan" | "equal"
    value: str              # e.g. "OVERLOADED" or "0.6"
    dxf_id: int = DXF_RED


@dataclass
class SheetSpec:
    name: str
    freeze_row: int = 1
    show_gridlines: bool = True
    col_widths: Dict[int, float] = field(default_factory=dict)
    row_heights: Dict[int, float] = field(default_factory=dict)
    cells: Dict[Tuple[int, int], CellSpec] = field(default_factory=dict)
    merges: List[str] = field(default_factory=list)
    cond_formats: List[CondFormatRule] = field(default_factory=list)
    auto_filter: Optional[str] = None
    charts: List[ChartSpec] = field(default_factory=list)

    @property
    def chart(self) -> Optional[ChartSpec]:
        return self.charts[0] if self.charts else None

    @chart.setter
    def chart(self, value: Optional[ChartSpec]) -> None:
        if value is None:
            self.charts = []
        else:
            self.charts = [value]

    def add_chart(self, chart_spec: ChartSpec) -> None:
        self.charts.append(chart_spec)

    def set_cell(
        self,
        row: int,
        col: int,
        value: Any = None,
        *,
        formula: Optional[str] = None,
        style: int = STYLE_NORMAL,
        is_date: bool = False,
    ) -> None:
        self.cells[(row, col)] = CellSpec(value=value, formula=formula, style=style, is_date=is_date)

    def write_merged(
        self,
        row: int,
        start_col: int,
        end_col: int,
        value: Any = None,
        *,
        formula: Optional[str] = None,
        style: int = STYLE_NORMAL,
        row_height: Optional[float] = None,
    ) -> None:
        """Write a styled value/formula into a horizontally merged cell range."""
        self.set_cell(row, start_col, value=value, formula=formula, style=style)
        for c in range(start_col + 1, end_col + 1):
            self.set_cell(row, c, "", style=style)
        if end_col > start_col:
            self.merges.append(f"{col_letter(start_col)}{row}:{col_letter(end_col)}{row}")
        if row_height is not None:
            self.row_heights[row] = max(self.row_heights.get(row, 0.0), row_height)

    def write_banner(self, title: str, subtitle: str, max_col: int = 8) -> None:
        self.write_merged(1, 1, max_col, title, style=STYLE_TITLE, row_height=30)
        self.write_merged(2, 1, max_col, subtitle, style=STYLE_SUBTITLE, row_height=22)

    def write_exec_banner(self, title: str, objective: str, max_col: int = 8) -> None:
        """Write an executive banner with title, 1-line objective, and live =TODAY() refresh date."""
        self.write_merged(1, 1, max_col, title, style=STYLE_TITLE, row_height=30)
        self.write_merged(2, 1, max_col - 2, objective, style=STYLE_SUBTITLE, row_height=24)
        self.set_cell(2, max_col - 1, "Refresh Date:", style=STYLE_META_LABEL)
        self.set_cell(2, max_col, formula="TODAY()", style=STYLE_META_DATE)

    def write_section_bar(self, row: int, text: str, max_col: int = 8) -> None:
        self.write_merged(row, 1, max_col, text, style=STYLE_SECTION, row_height=22)

    def write_kpi_strip(
        self,
        start_row: int,
        cards: List[Tuple[str, str, int, str]],
    ) -> int:
        """Write 4 executive KPI cards across columns A-H (2 cols each).

        Each card is (label, formula, value_style, one_line_explanation).
        Returns the last row used (start_row + 2).
        """
        self.row_heights[start_row] = 20
        self.row_heights[start_row + 1] = 28
        self.row_heights[start_row + 2] = 34
        for idx, (label, formula_str, val_style, desc) in enumerate(cards[:4]):
            c1 = idx * 2 + 1
            c2 = c1 + 1
            self.write_merged(start_row, c1, c2, label, style=STYLE_KPI_LABEL)
            self.write_merged(start_row + 1, c1, c2, formula=formula_str, style=val_style)
            self.write_merged(start_row + 2, c1, c2, desc, style=STYLE_KPI_DESC)
        return start_row + 2

    def write_table(
        self,
        start_row: int,
        headers: List[str],
        rows: List[Dict[str, Any]],
        col_styles: Optional[Dict[str, int]] = None,
        date_cols: Optional[set[str]] = None,
        extra_formula_cols: Optional[List[Tuple[str, Any, int]]] = None,
        formula_fill_to_row: Optional[int] = None,
        enable_autofilter: bool = True,
    ) -> int:
        """Write a header row + data rows + optional computed formula columns.

        If `formula_fill_to_row` is provided, extra formula columns are pre-filled
        down to that row so pasting additional rows in Excel auto-calculates without
        needing to drag formulas down. Returns last data row written.
        """
        col_styles = col_styles or {}
        date_cols = date_cols or set()
        extra_formula_cols = extra_formula_cols or []

        all_headers = list(headers) + [h for h, _, _ in extra_formula_cols]
        self.row_heights[start_row] = max(self.row_heights.get(start_row, 0.0), 26)
        for c_idx, h in enumerate(all_headers, start=1):
            self.set_cell(start_row, c_idx, h, style=STYLE_HEADER)
            self.col_widths[c_idx] = max(self.col_widths.get(c_idx, 12), min(36, len(h) + 5))

        for r_offset, rec in enumerate(rows, start=1):
            r = start_row + r_offset
            for c_idx, h in enumerate(headers, start=1):
                val = rec.get(h, "")
                is_dt = h in date_cols
                st = col_styles.get(h, STYLE_DATE if is_dt else STYLE_TEXT)
                if is_dt:
                    serial = to_excel_date(val)
                    self.set_cell(r, c_idx, serial if serial is not None else "", style=st, is_date=(serial is not None))
                else:
                    self.set_cell(r, c_idx, val, style=st)
                if val is not None and val != "":
                    self.col_widths[c_idx] = max(self.col_widths.get(c_idx, 12), min(36, len(str(val)) + 4))

            for extra_idx, (eh, fn_builder, estyle) in enumerate(extra_formula_cols, start=len(headers) + 1):
                formula_str = fn_builder(r)
                self.set_cell(r, extra_idx, formula=formula_str, style=estyle)
                self.col_widths[extra_idx] = max(self.col_widths.get(extra_idx, 14), min(32, len(eh) + 5))

        last_data_row = start_row + len(rows)
        if extra_formula_cols and formula_fill_to_row and formula_fill_to_row > last_data_row:
            for r in range(last_data_row + 1, formula_fill_to_row + 1):
                for extra_idx, (_, fn_builder, estyle) in enumerate(extra_formula_cols, start=len(headers) + 1):
                    self.set_cell(r, extra_idx, formula=fn_builder(r), style=estyle)

        if enable_autofilter and all_headers:
            filter_end_row = max(last_data_row, start_row + 1)
            self.auto_filter = f"A{start_row}:{col_letter(len(all_headers))}{filter_end_row}"

        return last_data_row


class WorkbookWriter:
    """Collects sheets and writes a complete, valid .xlsx file."""

    def __init__(self) -> None:
        self.sheets: List[SheetSpec] = []

    def add_sheet(self, name: str, freeze_row: int = 1, show_gridlines: bool = True) -> SheetSpec:
        sheet = SheetSpec(name=name[:31], freeze_row=freeze_row, show_gridlines=show_gridlines)
        self.sheets.append(sheet)
        return sheet

    def save(self, path: Path) -> Path:
        path.parent.mkdir(parents=True, exist_ok=True)

        # Assign drawing numbers (1 per sheet with >=1 chart) and global chart numbers
        sheet_drawings: Dict[int, Tuple[int, List[Tuple[int, ChartSpec]]]] = {}
        drawing_num = 0
        global_chart_num = 0
        for idx, sh in enumerate(self.sheets, start=1):
            if sh.charts:
                drawing_num += 1
                chart_list: List[Tuple[int, ChartSpec]] = []
                for ch in sh.charts:
                    global_chart_num += 1
                    chart_list.append((global_chart_num, ch))
                sheet_drawings[idx] = (drawing_num, chart_list)

        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", self._content_types_xml(drawing_num, global_chart_num))
            zf.writestr("_rels/.rels", self._root_rels_xml())
            zf.writestr("xl/workbook.xml", self._workbook_xml())
            zf.writestr("xl/_rels/workbook.xml.rels", self._workbook_rels_xml())
            zf.writestr("xl/styles.xml", self._styles_xml())

            for idx, sh in enumerate(self.sheets, start=1):
                has_drawing = idx in sheet_drawings
                if has_drawing:
                    d_num, chart_list = sheet_drawings[idx]
                    zf.writestr(f"xl/worksheets/_rels/sheet{idx}.xml.rels", self._sheet_rels_xml(d_num))
                    zf.writestr(f"xl/drawings/drawing{d_num}.xml", self._drawing_xml(chart_list))
                    zf.writestr(f"xl/drawings/_rels/drawing{d_num}.xml.rels", self._drawing_rels_xml(chart_list))
                    for c_num, ch_spec in chart_list:
                        zf.writestr(f"xl/charts/chart{c_num}.xml", self._chart_xml(ch_spec))
                zf.writestr(f"xl/worksheets/sheet{idx}.xml", self._sheet_xml(sh, has_drawing=has_drawing))
        return path

    def _content_types_xml(self, drawing_count: int, chart_count: int) -> str:
        overrides = [
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for idx in range(1, len(self.sheets) + 1):
            overrides.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
        for d_idx in range(1, drawing_count + 1):
            overrides.append(
                f'<Override PartName="/xl/drawings/drawing{d_idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
            )
        for c_idx in range(1, chart_count + 1):
            overrides.append(
                f'<Override PartName="/xl/charts/chart{c_idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(overrides)
            + "</Types>"
        )

    def _root_rels_xml(self) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            "</Relationships>"
        )

    def _workbook_xml(self) -> str:
        sheet_tags = []
        for idx, sh in enumerate(self.sheets, start=1):
            sheet_tags.append(
                f'<sheet name={quoteattr(sh.name)} sheetId="{idx}" r:id="rId{idx}"/>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<sheets>"
            + "".join(sheet_tags)
            + "</sheets>"
            '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
            "</workbook>"
        )

    def _workbook_rels_xml(self) -> str:
        rels = []
        for idx in range(1, len(self.sheets) + 1):
            rels.append(
                f'<Relationship Id="rId{idx}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{idx}.xml"/>'
            )
        style_rid = len(self.sheets) + 1
        rels.append(
            f'<Relationship Id="rId{style_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels)
            + "</Relationships>"
        )

    def _styles_xml(self) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="5">'
            '<numFmt numFmtId="164" formatCode="&quot;₹&quot;#,##0"/>'
            '<numFmt numFmtId="165" formatCode="#,##0"/>'
            '<numFmt numFmtId="166" formatCode="0.0%"/>'
            '<numFmt numFmtId="167" formatCode="0.0"/>'
            '<numFmt numFmtId="168" formatCode="yyyy-mm-dd"/>'
            "</numFmts>"
            '<fonts count="13">'
            # 0: Normal dark text
            '<font><sz val="10"/><color rgb="FF1F2937"/><name val="Calibri"/></font>'
            # 1: Table header white bold
            '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            # 2: Banner title white bold 15pt
            '<font><b/><sz val="15"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            # 3: Subtitle italic dark slate
            '<font><i/><sz val="10"/><color rgb="FF334155"/><name val="Calibri"/></font>'
            # 4: Section / Total bold navy
            '<font><b/><sz val="10"/><color rgb="FF1F4E79"/><name val="Calibri"/></font>'
            # 5: Red alert bold
            '<font><b/><sz val="10"/><color rgb="FF9C0006"/><name val="Calibri"/></font>'
            # 6: Amber alert bold
            '<font><b/><sz val="10"/><color rgb="FF9C6500"/><name val="Calibri"/></font>'
            # 7: Green alert bold
            '<font><b/><sz val="10"/><color rgb="FF006100"/><name val="Calibri"/></font>'
            # 8: KPI label bold 9.5pt navy
            '<font><b/><sz val="9.5"/><color rgb="FF1F4E79"/><name val="Calibri"/></font>'
            # 9: KPI big value 16pt bold navy
            '<font><b/><sz val="16"/><color rgb="FF0F2942"/><name val="Calibri"/></font>'
            # 10: KPI 1-line description italic 8.5pt muted slate
            '<font><i/><sz val="8.5"/><color rgb="FF475569"/><name val="Calibri"/></font>'
            # 11: Callout body 10pt dark charcoal
            '<font><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>'
            # 12: Action callout 10pt dark emerald
            '<font><b/><sz val="10"/><color rgb="FF065F46"/><name val="Calibri"/></font>'
            "</fonts>"
            '<fills count="12">'
            # 0: none
            '<fill><patternFill patternType="none"/></fill>'
            # 1: gray125 (required by OOXML spec)
            '<fill><patternFill patternType="gray125"/></fill>'
            # 2: Dark Navy (#1F4E79)
            '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>'
            # 3: Soft Steel Blue (#D9E1F2)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>'
            # 4: Light Gray Sub-banner (#EEF2F7)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFEEF2F7"/><bgColor indexed="64"/></patternFill></fill>'
            # 5: Soft Red (#FFC7CE)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>'
            # 6: Soft Amber (#FFEB9C)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/><bgColor indexed="64"/></patternFill></fill>'
            # 7: Soft Green (#C6EFCE)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/><bgColor indexed="64"/></patternFill></fill>'
            # 8: Pure White (#FFFFFF) for KPI cards
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>'
            # 9: KPI Desc soft ice (#F8FAFC)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>'
            # 10: Callout Ice Blue (#F0F7FF)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFF0F7FF"/><bgColor indexed="64"/></patternFill></fill>'
            # 11: Action Soft Emerald (#ECFDF5)
            '<fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>'
            "</fills>"
            '<borders count="6">'
            # 0: None
            "<border><left/><right/><top/><bottom/><diagonal/></border>"
            # 1: Thin gray all sides
            '<border>'
            '<left style="thin"><color rgb="FFD1D5DB"/></left>'
            '<right style="thin"><color rgb="FFD1D5DB"/></right>'
            '<top style="thin"><color rgb="FFD1D5DB"/></top>'
            '<bottom style="thin"><color rgb="FFD1D5DB"/></bottom>'
            "<diagonal/>"
            "</border>"
            # 2: KPI top (medium navy top, thin sides)
            '<border>'
            '<left style="thin"><color rgb="FFCBD5E1"/></left>'
            '<right style="thin"><color rgb="FFCBD5E1"/></right>'
            '<top style="medium"><color rgb="FF1F4E79"/></top>'
            '<bottom style="thin"><color rgb="FFE2E8F0"/></bottom>'
            "<diagonal/>"
            "</border>"
            # 3: KPI middle (thin sides only)
            '<border>'
            '<left style="thin"><color rgb="FFCBD5E1"/></left>'
            '<right style="thin"><color rgb="FFCBD5E1"/></right>'
            "<top/><bottom/><diagonal/>"
            "</border>"
            # 4: KPI bottom (thin sides + bottom)
            '<border>'
            '<left style="thin"><color rgb="FFCBD5E1"/></left>'
            '<right style="thin"><color rgb="FFCBD5E1"/></right>'
            '<top style="thin"><color rgb="FFE2E8F0"/></top>'
            '<bottom style="thin"><color rgb="FF94A3B8"/></bottom>'
            "<diagonal/>"
            "</border>"
            # 5: Callout left accent (medium navy left, thin other sides)
            '<border>'
            '<left style="medium"><color rgb="FF1F4E79"/></left>'
            '<right style="thin"><color rgb="FFCBD5E1"/></right>'
            '<top style="thin"><color rgb="FFCBD5E1"/></top>'
            '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
            "<diagonal/>"
            "</border>"
            "</borders>"
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="32">'
            # 0: Normal
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            # 1: Header
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
            # 2: Title banner
            '<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" indent="1"/></xf>'
            # 3: Subtitle
            '<xf numFmtId="0" fontId="3" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" wrapText="1" indent="1"/></xf>'
            # 4: Section header
            '<xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" indent="1"/></xf>'
            # 5: Data text
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center"/></xf>'
            # 6: Data int
            '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 7: Data INR
            '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 8: Data Pct
            '<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 9: Data Decimal
            '<xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 10: Data Date
            '<xf numFmtId="168" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 11: Total Label
            '<xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center"/></xf>'
            # 12: Total Int
            '<xf numFmtId="165" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 13: Total INR
            '<xf numFmtId="164" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 14: Total Pct
            '<xf numFmtId="166" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 15: Total Dec
            '<xf numFmtId="167" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 16: Red
            '<xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 17: Amber
            '<xf numFmtId="0" fontId="6" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 18: Green
            '<xf numFmtId="0" fontId="7" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 19: Meta Label (right-aligned bold navy on light sub-banner)
            '<xf numFmtId="0" fontId="4" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center"/></xf>'
            # 20: Meta Date (=TODAY() on light sub-banner)
            '<xf numFmtId="168" fontId="4" fillId="4" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 21: KPI Label
            '<xf numFmtId="0" fontId="8" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
            # 22: KPI Value Int
            '<xf numFmtId="165" fontId="9" fillId="8" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 23: KPI Value INR
            '<xf numFmtId="164" fontId="9" fillId="8" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 24: KPI Value Pct
            '<xf numFmtId="166" fontId="9" fillId="8" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 25: KPI Value Dec
            '<xf numFmtId="167" fontId="9" fillId="8" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 26: KPI Value Text
            '<xf numFmtId="0" fontId="9" fillId="8" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/></xf>'
            # 27: KPI 1-line Description
            '<xf numFmtId="0" fontId="10" fillId="9" borderId="4" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
            # 28: Callout Label (left navy accent)
            '<xf numFmtId="0" fontId="4" fillId="3" borderId="5" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" wrapText="1" indent="1"/></xf>'
            # 29: Callout Text (wrapped ice blue)
            '<xf numFmtId="0" fontId="11" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
            # 30: Action Text (wrapped soft emerald)
            '<xf numFmtId="0" fontId="12" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
            # 31: Wrapped Data Text
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
            "</cellXfs>"
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '<dxfs count="3">'
            '<dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'
            '<dxf><font><b/><color rgb="FF9C6500"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFEB9C"/></patternFill></fill></dxf>'
            '<dxf><font><b/><color rgb="FF006100"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>'
            "</dxfs>"
            "</styleSheet>"
        )

    def _sheet_xml(self, sh: SheetSpec, has_drawing: bool) -> str:
        # 1. sheetViews
        if sh.freeze_row > 0:
            pane = (
                f'<pane ySplit="{sh.freeze_row}" topLeftCell="A{sh.freeze_row + 1}" '
                'activePane="bottomLeft" state="frozen"/>'
            )
        else:
            pane = ""
        grid_attr = "" if sh.show_gridlines else ' showGridLines="0"'
        views_xml = f'<sheetViews><sheetView{grid_attr} workbookViewId="0">{pane}</sheetView></sheetViews>'

        # 2. sheetFormatPr
        fmt_xml = '<sheetFormatPr defaultRowHeight="20"/>'

        # 3. cols
        cols_xml = ""
        if sh.col_widths:
            col_tags = []
            for c_idx in sorted(sh.col_widths):
                w = max(10.0, min(80.0, float(sh.col_widths[c_idx])))
                col_tags.append(f'<col min="{c_idx}" max="{c_idx}" width="{w:.1f}" customWidth="1"/>')
            cols_xml = "<cols>" + "".join(col_tags) + "</cols>"

        # 4. sheetData
        rows_map: Dict[int, List[Tuple[int, CellSpec]]] = {}
        for (r, c), spec in sh.cells.items():
            rows_map.setdefault(r, []).append((c, spec))

        row_tags = []
        for r in sorted(rows_map):
            cell_tags = []
            for c, spec in sorted(rows_map[r], key=lambda x: x[0]):
                ref = f"{col_letter(c)}{r}"
                s_attr = f' s="{spec.style}"'
                if spec.formula is not None:
                    f_clean = spec.formula.lstrip("=")
                    cell_tags.append(f'<c r="{ref}"{s_attr}><f>{escape(f_clean)}</f></c>')
                elif spec.value is None or spec.value == "":
                    cell_tags.append(f'<c r="{ref}"{s_attr}/>')
                elif isinstance(spec.value, bool):
                    cell_tags.append(f'<c r="{ref}"{s_attr} t="b"><v>{1 if spec.value else 0}</v></c>')
                elif isinstance(spec.value, (int, float)):
                    cell_tags.append(f'<c r="{ref}"{s_attr}><v>{spec.value}</v></c>')
                else:
                    text = escape(str(spec.value))
                    cell_tags.append(f'<c r="{ref}"{s_attr} t="inlineStr"><is><t>{text}</t></is></c>')

            if r in sh.row_heights:
                ht = f' ht="{sh.row_heights[r]:.1f}" customHeight="1"'
            elif r == 1 and sh.merges:
                ht = ' ht="28" customHeight="1"'
            else:
                ht = ""
            row_tags.append(f'<row r="{r}"{ht}>' + "".join(cell_tags) + "</row>")
        data_xml = "<sheetData>" + "".join(row_tags) + "</sheetData>"

        # 5. autoFilter (must come after sheetData and before mergeCells)
        af_xml = f'<autoFilter ref="{sh.auto_filter}"/>' if sh.auto_filter else ""

        # 6. mergeCells
        merge_xml = ""
        if sh.merges:
            m_tags = "".join(f'<mergeCell ref="{m}"/>' for m in sh.merges)
            merge_xml = f'<mergeCells count="{len(sh.merges)}">{m_tags}</mergeCells>'

        # 7. conditionalFormatting
        cf_xml = ""
        if sh.cond_formats:
            cf_parts = []
            for p_idx, rule in enumerate(sh.cond_formats, start=1):
                if rule.operator == "containsText":
                    first_cell = rule.sqref.split(":")[0]
                    formula = f'NOT(ISERROR(SEARCH("{rule.value}",{first_cell})))'
                    cf_parts.append(
                        f'<conditionalFormatting sqref="{rule.sqref}">'
                        f'<cfRule type="containsText" dxfId="{rule.dxf_id}" priority="{p_idx}" '
                        f'operator="containsText" text={quoteattr(rule.value)}>'
                        f"<formula>{escape(formula)}</formula>"
                        "</cfRule></conditionalFormatting>"
                    )
                else:
                    cf_parts.append(
                        f'<conditionalFormatting sqref="{rule.sqref}">'
                        f'<cfRule type="cellIs" dxfId="{rule.dxf_id}" priority="{p_idx}" '
                        f'operator="{rule.operator}">'
                        f"<formula>{escape(rule.value)}</formula>"
                        "</cfRule></conditionalFormatting>"
                    )
            cf_xml = "".join(cf_parts)

        # 8. drawing
        drawing_xml = '<drawing r:id="rId1"/>' if has_drawing else ""

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            + views_xml
            + fmt_xml
            + cols_xml
            + data_xml
            + af_xml
            + merge_xml
            + cf_xml
            + drawing_xml
            + "</worksheet>"
        )

    def _sheet_rels_xml(self, drawing_num: int) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
            f'Target="../drawings/drawing{drawing_num}.xml"/>'
            "</Relationships>"
        )

    def _drawing_rels_xml(self, chart_list: List[Tuple[int, ChartSpec]]) -> str:
        rels = []
        for local_idx, (c_num, _) in enumerate(chart_list, start=1):
            rels.append(
                f'<Relationship Id="rId{local_idx}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" '
                f'Target="../charts/chart{c_num}.xml"/>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels)
            + "</Relationships>"
        )

    def _drawing_xml(self, chart_list: List[Tuple[int, ChartSpec]]) -> str:
        anchors = []
        for local_idx, (_, chart) in enumerate(chart_list, start=1):
            # Subtle 95250 EMU (~10px) padding on left/top when side-by-side so charts breathe cleanly
            col_off = 95250 if chart.from_col > 0 else 0
            anchors.append(
                "<xdr:twoCellAnchor>"
                f"<xdr:from><xdr:col>{chart.from_col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>"
                f"<xdr:row>{chart.from_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
                f"<xdr:to><xdr:col>{chart.to_col}</xdr:col><xdr:colOff>0</xdr:colOff>"
                f"<xdr:row>{chart.to_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
                '<xdr:graphicFrame macro="">'
                "<xdr:nvGraphicFramePr>"
                f'<xdr:cNvPr id="{local_idx + 1}" name="MIS Chart {local_idx}"/>'
                "<xdr:cNvGraphicFramePr/>"
                "</xdr:nvGraphicFramePr>"
                '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
                "<a:graphic>"
                '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId{local_idx}"/>'
                "</a:graphicData>"
                "</a:graphic>"
                "</xdr:graphicFrame>"
                "<xdr:clientData/>"
                "</xdr:twoCellAnchor>"
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            + "".join(anchors)
            + "</xdr:wsDr>"
        )

    def _chart_xml(self, chart: ChartSpec) -> str:
        palette = ["1F4E79", "ED7D31", "2E75B6", "70AD47", "7030A0", "FFC000"]
        sh_ref = f"'{chart.sheet_name}'"
        ctype = chart.resolved_type()

        if ctype in ("pie", "doughnut"):
            s_title, val_ref = chart.val_series[0]
            d_lbls = (
                "<c:dLbls>"
                '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>'
                '<c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/>'
                "</c:dLbls>"
            )
            ser_xml = (
                "<c:ser>"
                '<c:idx val="0"/><c:order val="0"/>'
                f"<c:tx><c:v>{escape(s_title)}</c:v></c:tx>"
                f"{d_lbls}"
                f"<c:cat><c:strRef><c:f>{sh_ref}!{chart.cat_range}</c:f></c:strRef></c:cat>"
                f"<c:val><c:numRef><c:f>{sh_ref}!{val_ref}</c:f></c:numRef></c:val>"
                "</c:ser>"
            )
            if ctype == "pie":
                plot_body = f'<c:pieChart><c:varyColors val="1"/>{ser_xml}</c:pieChart>'
            else:
                plot_body = f'<c:doughnutChart><c:varyColors val="1"/>{ser_xml}<c:holeSize val="55"/></c:doughnutChart>'
            legend_pos = "r"
        elif ctype == "line":
            ser_parts = []
            for idx, (s_title, val_ref) in enumerate(chart.val_series):
                color = palette[idx % len(palette)]
                ser_parts.append(
                    "<c:ser>"
                    f'<c:idx val="{idx}"/><c:order val="{idx}"/>'
                    f"<c:tx><c:v>{escape(s_title)}</c:v></c:tx>"
                    f'<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln></c:spPr>'
                    '<c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>'
                    f"<c:cat><c:strRef><c:f>{sh_ref}!{chart.cat_range}</c:f></c:strRef></c:cat>"
                    f"<c:val><c:numRef><c:f>{sh_ref}!{val_ref}</c:f></c:numRef></c:val>"
                    '<c:smooth val="0"/>'
                    "</c:ser>"
                )
            plot_body = (
                '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
                + "".join(ser_parts)
                + '<c:axId val="1001"/><c:axId val="1002"/></c:lineChart>'
                "<c:catAx>"
                '<c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
                '<c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/>'
                '<c:crossAx val="1002"/><c:crosses val="autoZero"/>'
                "</c:catAx>"
                "<c:valAx>"
                '<c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
                '<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>'
                '<c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/>'
                "</c:valAx>"
            )
            legend_pos = "b"
        else:
            bar_dir = "bar" if ctype == "bar" else "col"
            cat_pos = "l" if bar_dir == "bar" else "b"
            val_pos = "b" if bar_dir == "bar" else "l"
            ser_parts = []
            for idx, (s_title, val_ref) in enumerate(chart.val_series):
                color = palette[idx % len(palette)]
                ser_parts.append(
                    "<c:ser>"
                    f'<c:idx val="{idx}"/><c:order val="{idx}"/>'
                    f"<c:tx><c:v>{escape(s_title)}</c:v></c:tx>"
                    f'<c:spPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></c:spPr>'
                    f"<c:cat><c:strRef><c:f>{sh_ref}!{chart.cat_range}</c:f></c:strRef></c:cat>"
                    f"<c:val><c:numRef><c:f>{sh_ref}!{val_ref}</c:f></c:numRef></c:val>"
                    "</c:ser>"
                )
            plot_body = (
                "<c:barChart>"
                f'<c:barDir val="{bar_dir}"/>'
                '<c:grouping val="clustered"/>'
                '<c:varyColors val="0"/>'
                + "".join(ser_parts)
                + '<c:axId val="1001"/><c:axId val="1002"/>'
                "</c:barChart>"
                "<c:catAx>"
                '<c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
                f'<c:delete val="0"/><c:axPos val="{cat_pos}"/><c:tickLblPos val="nextTo"/>'
                '<c:crossAx val="1002"/><c:crosses val="autoZero"/>'
                "</c:catAx>"
                "<c:valAx>"
                '<c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
                f'<c:delete val="0"/><c:axPos val="{val_pos}"/><c:majorGridlines/>'
                '<c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/>'
                "</c:valAx>"
            )
            legend_pos = "b"

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<c:chart>"
            "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>"
            f'<a:p><a:r><a:rPr lang="en-IN" sz="1100" b="1"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:rPr>'
            f"<a:t>{escape(chart.title)}</a:t></a:r></a:p>"
            '</c:rich></c:tx><c:overlay val="0"/></c:title>'
            f"<c:plotArea><c:layout/>{plot_body}</c:plotArea>"
            f'<c:legend><c:legendPos val="{legend_pos}"/><c:overlay val="0"/></c:legend>'
            '<c:plotVisOnly val="1"/>'
            "</c:chart>"
            '<c:spPr>'
            '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            '<a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln>'
            "</c:spPr>"
            "</c:chartSpace>"
        )
