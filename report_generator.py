"""读取门店原始 Excel，生成 7195 Weekly Report。"""
import argparse
import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from fractions import Fraction
from itertools import chain
from os import link
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import BinaryIO, Iterable, Optional, Union
from unicodedata import east_asian_width
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from defusedxml.common import DefusedXmlException
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from pivot_report import add_sales_pivot


MEN = frozenset({"MN", "MA"})
WOMEN = frozenset({"WM", "WA"})
GENDER_DEPARTMENTS = MEN | WOMEN
REPORT_VERSION = Path(__file__).with_name("VERSION").read_text(encoding="ascii").strip()
REPORT_TITLE = f"7195 Weekly Report V{REPORT_VERSION} Release"
RANKING_SERIES = (("CL", "CL"), ("PL", "PL"), ("PO", "POLO"))
RANKING_BRANDS = frozenset(brand for brand, _ in RANKING_SERIES)
MONEY = '"¥"#,##0;"¥"-#,##0;"¥"0'
AUDIT_MONEY = '"¥"#,##0.00##;"¥"-#,##0.00##;"¥"0.00'
QUANTITY = '#,##0.########'
INTEGER = '#,##0'
PERCENT = '0.0%'
NAVY = "182C47"
THIN_BORDER = Border(bottom=Side(style="thin", color="D8E0E8"))


class ReportError(ValueError):
    """原始报表无法读取，或所选报表参数无效。"""


@dataclass(frozen=True)
class Employee:
    number: str
    name: str


@dataclass(frozen=True)
class Sales:
    quantity: Decimal = Decimal(0)
    amount: Decimal = Decimal(0)

    def __add__(self, other: "Sales") -> "Sales":
        return Sales(self.quantity + other.quantity, self.amount + other.amount)

    @property
    def aur(self) -> Optional[Decimal]:
        return self.amount / self.quantity if self.quantity else None

    @property
    def flags(self) -> tuple[str, ...]:
        flags = []
        if self.quantity < 0:
            flags.append("负件数")
        if self.amount < 0:
            flags.append("负金额")
        if self.quantity == 0 and self.amount != 0:
            flags.append("零件数但有金额")
        return tuple(flags)


@dataclass(frozen=True)
class Detail:
    row: int
    employee: Employee
    class_code: str
    department: str
    brand: str
    product_class: str
    sales: Sales
    source_department: str = ""
    source_sub_department: str = ""


@dataclass(frozen=True)
class SourceTotal:
    row: int
    employee: Optional[Employee]
    sales: Sales
    first_row: int = 1


@dataclass(frozen=True)
class RawReport:
    sheet_name: str
    employees: tuple[Employee, ...]
    details: tuple[Detail, ...]
    source_totals: tuple[SourceTotal, ...]
    start_date: Optional[date]
    end_date: Optional[date]


@dataclass(frozen=True)
class EmployeeSales:
    employee: Employee
    sales: Sales


@dataclass(frozen=True)
class Summary:
    name: str
    rows: tuple[EmployeeSales, ...]
    total: Sales


def _label(value: object) -> str:
    return str(value).strip() if value is not None else ""


def _number(value: object, cell: str) -> Decimal:
    try:
        number = Decimal(str(value).strip())
        if number.is_finite():
            return number
    except InvalidOperation:
        pass
    raise ReportError(f"{cell} 缺少有效的净销售数值，请检查第一张工作表。")


def _sales(quantity: object, amount: object, row: int, columns=("AE", "AL")) -> Sales:
    return Sales(_number(quantity, f"{columns[0]}{row}"),
                 _number(amount, f"{columns[1]}{row}"))


def parse_report(source: Union[str, Path, BinaryIO]) -> RawReport:
    """只读取第一张工作表，合并单元格使用左上角的值。"""
    if isinstance(source, (str, Path)) and Path(source).suffix.lower() != ".xlsx":
        raise ReportError("请选择 .xlsx 格式的原始报表。")
    try:
        workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
        try:
            if not workbook.worksheets:
                raise ReportError("文件没有工作表。")
            return _parse_sheet(workbook.worksheets[0])
        finally:
            workbook.close()
    except ReportError:
        raise
    except FileNotFoundError as error:
        raise ReportError(f"找不到原始报表：{source}。请检查文件名和路径。") from error
    except IsADirectoryError as error:
        raise ReportError(f"请选择原始 Excel 文件，当前路径是文件夹：{source}。") from error
    except PermissionError as error:
        raise ReportError(f"没有权限读取原始报表：{source}。") from error
    except (BadZipFile, InvalidFileException, KeyError, OSError, ValueError,
            ParseError, DefusedXmlException) as error:
        raise ReportError("无法打开 Excel，请检查文件是否为有效的 .xlsx。") from error


def _date_only(value: object) -> Optional[date]:
    if isinstance(value, datetime):
        return value.date()
    return value if isinstance(value, date) else None


def _parse_sheet(sheet) -> RawReport:
    employees = {}
    details = []
    totals = []
    employee = None
    employee_start = 1
    start_date = end_date = None
    net_header_row = None
    header_ready = False
    report_total_seen = False
    saw_content = False

    # Some exporters leave an incorrect used-range hint in the worksheet.
    sheet.reset_dimensions()
    for row, values in enumerate(sheet.iter_rows(values_only=True), 1):
        if not any(_label(value) for value in values):
            continue
        saw_content = True
        a, f, g, h, k, n, ae, ai, al, an = (
            values[i] if i < len(values) else None for i in (0, 5, 6, 7, 10, 13, 30, 34, 37, 39)
        )
        label = _label(a).rstrip(":：").casefold()
        class_code = _label(h)
        if report_total_seen:
            raise ReportError(f"第 {row} 行出现在报表总计之后，请检查第一张工作表。")

        if label == "report date" and not employees:
            start_date, end_date = _date_only(f), _date_only(k)
            continue
        if label == "employee":
            if employee and not header_ready:
                raise ReportError(f"第 {employee_start - 1} 行员工的 Net Sales 或 Class 表头不完整。")
            number, separator, name = _label(n).partition("-")
            number, name = number.strip(), name.strip()
            if not (number and separator and name):
                raise ReportError(f"N{row} 应包含「员工编号-姓名」。")
            employee = Employee(number, name)
            employee_start = row + 1
            if employees.setdefault(number, employee) != employee:
                raise ReportError(f"原表中的员工编号 {number} 对应多个姓名，请检查 N{row}。")
            net_header_row, header_ready = None, False
            continue

        shifted_total = _label(g).rstrip(":：").casefold() == "report total"
        if shifted_total or label in {"total", "grand total", "report total"}:
            if employee and not header_ready:
                raise ReportError(f"第 {row} 行之前缺少完整的 Net Sales 或 Class 表头。")
            if class_code:
                raise ReportError(f"第 {row} 行同时包含汇总标签和 H 列商品编码。")
            if label == "total" and employee and not shifted_total:
                totals.append(SourceTotal(row, employee, _sales(ae, al, row), employee_start))
            else:
                sales = _sales(ai, an, row, ("AI", "AN")) if shifted_total else _sales(ae, al, row)
                totals.append(SourceTotal(row, None, sales))
                report_total_seen = True
            employee = None
            net_header_row, header_ready = None, False
            continue

        if employee and (label == "dept# - department name" or _label(ae).casefold() == "net sales"):
            if class_code or _label(ae).casefold() != "net sales":
                raise ReportError(f"AE{row} 应为 Net Sales 分组表头，请检查列位置。")
            for column, value in enumerate(values[31:38], 32):
                if _label(value):
                    address = f"{get_column_letter(column)}{row}"
                    raise ReportError(f"{address} 出现额外分组标题，无法确认 AL 列属于 Net Sales。")
            net_header_row, header_ready = row, False
            continue
        if employee and (label == "dept#" or class_code.casefold() == "class"):
            if net_header_row is None:
                raise ReportError(f"第 {row} 行上方缺少 AE 列 Net Sales 分组表头。")
            if class_code.casefold() != "class":
                raise ReportError(f"H{row} 应为 Class 商品表头。")
            if _label(ae).casefold() not in {"total itm#", "total item#"}:
                raise ReportError(f"AE{row} 应为 Net Sales 数量表头 Total Itm#。")
            if _label(al).casefold() != "amt":
                raise ReportError(f"AL{row} 应为 Net Sales 金额表头 Amt。")
            net_header_row, header_ready = None, True
            continue

        if not class_code:
            sales_columns = (13, 15, 17, 19, 22, 24, 30, 37)
            if employee or any(i < len(values) and _label(values[i]) for i in sales_columns):
                raise ReportError(f"H{row} 缺少 Class 商品编码，或第 {row} 行的报表结构无法识别。")
            if employees:
                raise ReportError(f"第 {row} 行位于员工区块之外，报表结构无法识别。")
            continue

        if employee is None:
            raise ReportError(f"第 {row} 行商品明细找不到上方的员工标题。")
        if not header_ready:
            raise ReportError(f"第 {row} 行商品明细之前缺少完整的 Net Sales 或 Class 表头。")
        parts = re.fullmatch(r"([A-Za-z0-9]{2})([A-Za-z0-9]{2})(\S.*)", class_code)
        if not parts:
            raise ReportError(f"H{row} 的 Class 商品编码无法拆分：{class_code}")
        department, brand, product_class = parts.groups()
        details.append(Detail(row, employee, class_code, department.upper(), brand.upper(),
                              product_class, _sales(ae, al, row), _label(a), _label(values[1])))

    if not saw_content:
        raise ReportError("第一张工作表为空。")
    if not employees:
        raise ReportError("第一张工作表没有 Employee 员工标题。")
    if employee and not header_ready:
        raise ReportError(f"第 {employee_start - 1} 行员工的 Net Sales 或 Class 表头不完整。")
    if not details and not totals:
        raise ReportError("第一张工作表没有商品明细或可核对的销售合计。")

    report = RawReport(sheet.title, tuple(employees.values()), tuple(details), tuple(totals),
                       start_date, end_date)
    for scope, row, _, name, source_qty, actual_qty, source_amount, actual_amount, status in _source_checks(report):
        if status == "有差异":
            subject = f"{name} 的员工小计" if name else scope
            raise ReportError(
                f"第 {row} 行{subject}与明细不一致。"
                f"原表为 {source_qty} 件、¥{source_amount}，明细为 {actual_qty} 件、¥{actual_amount}。"
            )
    return report


def _excluded_ids(report: RawReport, employee_ids: Iterable[str]) -> frozenset[str]:
    selected = frozenset(employee_ids)
    unknown = selected - {employee.number for employee in report.employees}
    if unknown:
        raise ReportError(f"找不到要排除的员工编号：{'、'.join(sorted(unknown))}。")
    return selected


def _totals(details: Iterable[Detail]) -> Sales:
    return sum((detail.sales for detail in details), Sales())


def summarize(report: RawReport, exclude_employee_ids: Iterable[str] = ()) -> tuple[Summary, ...]:
    excluded = _excluded_ids(report, exclude_employee_ids)
    eligible = [detail for detail in report.details
                if detail.brand == "PO" and detail.employee.number not in excluded]
    return (
        _summarize_details("WTD", eligible),
        _summarize_details("MPOLO", (detail for detail in eligible if detail.department in MEN)),
        _summarize_details("WPOLO", (detail for detail in eligible if detail.department in WOMEN)),
    )


def _summarize_details(name: str, details: Iterable[Detail],
                       employees: Iterable[Employee] = ()) -> Summary:
    employee_totals = defaultdict(Sales)
    employee_totals.update(dict.fromkeys(employees, Sales()))
    for detail in details:
        employee_totals[detail.employee] += detail.sales
    rows = [EmployeeSales(employee, sales) for employee, sales in employee_totals.items()]
    rows.sort(key=lambda row: (-row.sales.amount, row.employee.number))
    return Summary(name, tuple(rows), sum((row.sales for row in rows), Sales()))


def _rankings(included: tuple[Detail, ...], employees: tuple[Employee, ...]) -> tuple[Summary, ...]:
    series = tuple(_summarize_details(title, (detail for detail in included if detail.brand == brand),
                                      employees)
                   for brand, title in RANKING_SERIES)
    return (*series, _summarize_details("TOTAL", included, employees))


def _write(sheet, row: int, column: int, value, number_format=None):
    cell = sheet.cell(row, column, value)
    if isinstance(value, str):
        cell.data_type = "s"
    if number_format:
        cell.number_format = number_format
    return cell


def _fill(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


def _header(sheet, row: int, column: int, labels: Iterable[str]):
    for index, label in enumerate(labels, column):
        cell = _write(sheet, row, index, label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = _fill(NAVY)
        cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[row].height = 22


def _display_table(sheet, title_row, start, title, labels, widths, total_row):
    """Format the eight presentation tables without changing their cell values."""
    end = start + len(labels) - 1
    sheet.merge_cells(start_row=title_row, start_column=start, end_row=title_row, end_column=end)
    _write(sheet, title_row, start, title)
    for column, label in enumerate(labels, start):
        _write(sheet, title_row + 1, column, label)

    center = Alignment(horizontal="center", vertical="center")
    for row in range(title_row, total_row + 1):
        heading = row <= title_row + 1
        size = 22 if row == title_row else 18 if heading else 14
        sheet.row_dimensions[row].height = 34 if row == title_row else 28 if heading else 22
        for column in range(start, end + 1):
            cell = sheet.cell(row, column)
            cell.alignment = center
            cell.font = Font(size=size, bold=heading or row == total_row,
                             color="FFFFFF" if heading else NAVY if row == total_row else None)
            if heading or row == total_row:
                cell.fill = _fill(NAVY if heading else "E4EDF6")
            if not heading:
                cell.border = THIN_BORDER

    for column, minimum in enumerate(widths, start):
        width = minimum
        for row in range(title_row + 1, total_row + 1):
            cell = sheet.cell(row, column)
            value = cell.value
            if cell.data_type == "f" or value is None:
                continue
            if isinstance(value, str):
                units = sum(2 if east_asian_width(char) in {"F", "W"} else 1 for char in value)
                need = units * (1.65 if row == title_row + 1 else 1.28) + 2
            else:
                if cell.number_format == MONEY:
                    display = f"¥{value:,.0f}"
                elif cell.number_format == PERCENT:
                    display = f"{value:.1%}"
                elif cell.number_format == INTEGER:
                    display = f"{value:,.0f}"
                else:
                    display = str(value)
                need = len(display) * 1.29 + 2
            width = max(width, need)
        sheet.column_dimensions[get_column_letter(column)].width = min(255, width)


def _weekly_sheet(workbook, summaries: tuple[Summary, ...], period: Optional[tuple[date, date]]):
    sheet = workbook.create_sheet("PO Weekly Report")
    sheet.sheet_view.showGridLines = False
    title_row = 1
    if period:
        sheet.merge_cells("A1:O1")
        caption = _write(sheet, 1, 1, f"销售周报  |  {period[0].isoformat()} 至 {period[1].isoformat()}")
        caption.font = Font(size=13, bold=True, color=NAVY)
        caption.alignment = Alignment(horizontal="center", vertical="center")
        sheet.row_dimensions[1].height = 26
        title_row = 2
    first_detail_row = title_row + 2
    sheet.freeze_panes = f"A{first_detail_row}"

    for summary, start in zip(summaries, (1, 7, 12)):
        wtd = summary.name == "WTD"
        labels = ("SA", "数量", "金额", "OTO", "占比") if wtd else ("SA", "数量", "金额", "AUR")
        total_row = len(summary.rows) + first_detail_row
        for row, employee_sales in enumerate(summary.rows, first_detail_row):
            _write_sales_row(sheet, row, start, employee_sales.employee.name, employee_sales.sales)
            if wtd:
                _write(sheet, row, start + 3, None, MONEY).fill = _fill("EFF6FE")
                sheet.cell(row, start + 4, f'=IF(OR(NOT(ISNUMBER(D{row})),C{row}=0),"",D{row}/C{row})')
                sheet.cell(row, start + 4).number_format = PERCENT
            else:
                _write(sheet, row, start + 3, employee_sales.sales.aur, MONEY)
        _write_sales_row(sheet, total_row, start, "Total", summary.total)
        if wtd:
            _write_oto_total(sheet, first_detail_row, total_row)
        else:
            _write(sheet, total_row, start + 3, summary.total.aur, MONEY)
        widths = (20, 8, 14, 14, 10) if wtd else (20, 8, 14, 12)
        _display_table(sheet, title_row, start, summary.name, labels, widths, total_row)

    sheet.column_dimensions["F"].width = 3
    sheet.column_dimensions["K"].width = 3


def _write_sales_row(sheet, row: int, start: int, name: str, sales: Sales):
    _write(sheet, row, start, name)
    quantity_format = INTEGER if sales.quantity == sales.quantity.to_integral_value() else QUANTITY
    _write(sheet, row, start + 1, sales.quantity, quantity_format)
    _write(sheet, row, start + 2, sales.amount, MONEY)


def _show_in_ranking(name: str, hidden_first_names: frozenset[str]) -> bool:
    return name.casefold().split(maxsplit=1)[0] not in hidden_first_names


def _ranking_sheet(workbook, rankings: tuple[Summary, ...], hidden_first_names: frozenset[str]):
    sheet = workbook.active
    sheet.title = "Sales Ranking"
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A3"
    last_row = 3

    for start in (4, 8, 12):
        sheet.column_dimensions[get_column_letter(start)].width = 3

    for start, summary in zip((1, 5, 9, 13), rankings):
        entries = [(entry.employee.name, entry.sales) for entry in summary.rows
                   if _show_in_ranking(entry.employee.name, hidden_first_names)]
        entries.append(("总计", summary.total))
        last_row = max(last_row, len(entries) + 2)
        for row, (name, sales) in enumerate(entries, 3):
            _write_sales_row(sheet, row, start, name, sales)
            sheet.cell(row, start + 1).number_format = INTEGER
        _display_table(sheet, 1, start, summary.name, ("员工", "数量", "金额"),
                       (20, 8, 14), len(entries) + 2)

    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.fitToWidth = sheet.page_setup.fitToHeight = 1
    sheet.print_area = f"A1:O{last_row}"


def _lux_sheet(workbook, rankings: tuple[Summary, ...], hidden_first_names: frozenset[str]):
    sheet = workbook.create_sheet("Lux Ranking")
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "C3"
    cl, pl, _, total = rankings
    cl_by_employee = {entry.employee: entry.sales.amount for entry in cl.rows}
    pl_by_employee = {entry.employee: entry.sales.amount for entry in pl.rows}
    rows = []
    for entry in total.rows:
        employee = entry.employee
        if _show_in_ranking(employee.name, hidden_first_names):
            cl_amount, pl_amount = cl_by_employee[employee], pl_by_employee[employee]
            combined = cl_amount + pl_amount
            amount = entry.sales.amount
            proportion = Fraction(combined) / Fraction(amount) if amount else Fraction(0)
            rows.append((employee, cl_amount, pl_amount, combined, amount, proportion))

    for row, (employee, cl_amount, pl_amount, combined, amount, proportion) in enumerate(rows, 3):
        _write(sheet, row, 1, row - 2, INTEGER)
        _write(sheet, row, 2, employee.name)
        for column, value in enumerate((cl_amount, pl_amount, combined, amount), 3):
            _write(sheet, row, column, value, MONEY)
        _write(sheet, row, 7, float(proportion), PERCENT)

    total_row = len(rows) + 3
    combined = cl.total.amount + pl.total.amount
    _write(sheet, total_row, 2, "总计")
    for column, value in enumerate((cl.total.amount, pl.total.amount, combined, total.total.amount), 3):
        _write(sheet, total_row, column, value, MONEY)
    proportion = combined / total.total.amount if total.total.amount else Decimal(0)
    _write(sheet, total_row, 7, proportion, PERCENT)
    _display_table(sheet, 1, 1, "Luxury 销售贡献排名表",
                   ("排名", "员工", "CL", "PL", "CL+PL", "TOTAL", "占比"),
                   (9, 20, 11, 11, 12, 12, 10), total_row)


def _write_oto_total(sheet, first_detail_row: int, total_row: int):
    sheet.cell(total_row, 4).number_format = MONEY
    sheet.cell(total_row, 5).number_format = PERCENT
    if total_row == first_detail_row:
        return
    last = total_row - 1
    amounts = f"D{first_detail_row}:D{last}"
    sheet.cell(total_row, 4, f'=IF(COUNT({amounts})=0,"",SUM({amounts}))')
    sheet.cell(total_row, 5, f'=IF(OR(NOT(ISNUMBER(D{total_row})),C{total_row}=0),"",D{total_row}/C{total_row})')
    note_row = total_row + 1
    sheet.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)
    note = sheet.cell(note_row, 1, f'=IF(COUNT({amounts})<ROWS({amounts}),"OTO 数据尚未填写完整","")')
    note.font = Font(size=14, color="9C5700", italic=True)
    note.alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[note_row].height = 22
    sheet.conditional_formatting.add(
        f"E{first_detail_row}:E{last}",
        FormulaRule(formula=[f"AND(ISNUMBER(E{first_detail_row}),E{first_detail_row}<10%)"],
                                   fill=_fill("FCE8E6"), font=Font(color="9C1616"))
    )


def _detail_values(detail: Detail, excluded: frozenset[str]) -> tuple:
    return (detail.row, detail.employee.number, detail.employee.name, detail.class_code,
            detail.department, detail.brand, detail.product_class, detail.sales.quantity,
            detail.sales.amount, "是" if detail.employee.number in excluded else "否")


DETAIL_COLUMNS = ("原表行号", "员工编号", "SA", "原始 Class", "Department", "Brand",
                  "Class", "Net Sales 件数", "Net Sales 金额", "排除员工")


def _table(sheet, row: int, labels: tuple, records: Iterable, formats=None) -> int:
    _header(sheet, row, 1, labels)
    formats = formats or {}
    for record in records:
        row += 1
        for column, value in enumerate(record, 1):
            number_format = formats.get(column)
            if isinstance(value, Decimal) and number_format == QUANTITY:
                if value == value.to_integral_value():
                    number_format = INTEGER
            _write(sheet, row, column, value, number_format)
    return row


def _sheet_setup(sheet, widths: tuple, freeze: str):
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = freeze
    for column, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(column)].width = width


def _cleaned_sheet(workbook, report: RawReport, excluded: frozenset[str]):
    sheet = workbook.create_sheet("Cleaned Data")
    _sheet_setup(sheet, (12, 14, 22, 39, 16, 12, 35, 19, 21, 14, 12, 34, 42), "D2")
    labels = (*DETAIL_COLUMNS, "男女装", "原始 Dept#", "原始 Sub Dept")
    genders = {**dict.fromkeys(MEN, "男装"), **dict.fromkeys(WOMEN, "女装")}
    records = ((*_detail_values(detail, excluded), genders.get(detail.department, "未分类"),
                detail.source_department, detail.source_sub_department) for detail in report.details)
    _table(sheet, 1, labels, records, {8: QUANTITY, 9: AUDIT_MONEY})
    return sheet


def _source_checks(report: RawReport):
    report_sales = _totals(report.details)
    detail_index = 0
    for total in report.source_totals:
        block_sales = Sales()
        while detail_index < len(report.details) and report.details[detail_index].row < total.row:
            detail = report.details[detail_index]
            if detail.row >= total.first_row:
                block_sales += detail.sales
            detail_index += 1
        is_employee = total.employee is not None
        actual = block_sales if is_employee else report_sales
        yield ("员工小计" if is_employee else "原表总计", total.row,
               total.employee.number if is_employee else None,
               total.employee.name if is_employee else None, total.sales.quantity, actual.quantity,
               total.sales.amount, actual.amount, "一致" if actual == total.sales else "有差异")


def polo_sales_gap(summaries: tuple[Summary, ...]) -> Sales:
    """WTD 与男女装合计的净销售差额。"""
    wtd, men, women = (summary.total for summary in summaries)
    return Sales(wtd.quantity - men.quantity - women.quantity, wtd.amount - men.amount - women.amount)


def _summary_checks(report: RawReport, excluded: frozenset[str], summaries: tuple[Summary, ...]):
    included = [detail for detail in report.details if detail.employee.number not in excluded]
    other_po = _totals(detail for detail in included
                       if detail.brand == "PO" and detail.department not in GENDER_DEPARTMENTS)
    wtd, men, women = (summary.total for summary in summaries)
    gap = polo_sales_gap(summaries)
    groups = (
        ("原始明细 · 全系列", _totals(report.details), f"{len(report.details)} 条"),
        ("纳入明细 · 全系列", _totals(included), f"{len(included)} 条"),
        ("排除明细 · 全系列", _totals(detail for detail in report.details
                                   if detail.employee.number in excluded), f"{len(excluded)} 位员工"),
        ("WTD", wtd, "全部 PO"),
        ("MPOLO", men, "MN / MA"),
        ("WPOLO", women, "WM / WA"),
        ("其他部门 · PO", other_po, "纳入 WTD"),
        ("WTD 与男女装差额", gap, "和其他部门 PO 一致" if gap == other_po else "有差异"),
    )
    for name, sales, note in groups:
        yield name, sales.quantity, sales.amount, note


def _audit_sheet(workbook, report: RawReport, excluded: frozenset[str], summaries: tuple[Summary, ...],
                 included: tuple[Detail, ...], rankings: tuple[Summary, ...]):
    sheet = workbook.create_sheet("Data Check")
    _sheet_setup(sheet, (26, 14, 22, 39, 17, 17, 35, 19, 21, 14, 43), "A1")
    _write(sheet, 1, 1, "原始工作表")
    _write(sheet, 1, 2, report.sheet_name)
    _write(sheet, 2, 1, "原始报表周期")
    for column, day in enumerate((report.start_date, report.end_date), 2):
        _write(sheet, 2, column, day, "yyyy-mm-dd")

    row = _table(sheet, 4, ("销售核对", "件数", "金额", "说明"),
                 _summary_checks(report, excluded, summaries), {2: QUANTITY, 3: AUDIT_MONEY})
    row = _table(sheet, row + 2, ("原表汇总核对", "原表行号", "员工编号", "SA", "原表件数",
                                  "明细件数", "原表金额", "明细金额", "核对结果"),
                 _source_checks(report), {5: QUANTITY, 6: QUANTITY, 7: AUDIT_MONEY, 8: AUDIT_MONEY})
    row = _table(sheet, row + 2, ("员工筛选", "员工编号", "SA", "排除状态"),
                 (("员工", employee.number, employee.name,
                   "已排除" if employee.number in excluded else "已纳入") for employee in report.employees))

    other_po = (detail for detail in report.details
                if detail.brand == "PO" and detail.department not in GENDER_DEPARTMENTS)
    row = _table(sheet, row + 2, ("其他部门 PO · 原表行号", *DETAIL_COLUMNS[1:]),
                 (_detail_values(detail, excluded) for detail in other_po), {8: QUANTITY, 9: AUDIT_MONEY})
    row = _table(sheet, row + 2, ("异常明细 · 原表行号", *DETAIL_COLUMNS[1:], "异常"),
                 ((*_detail_values(detail, excluded), "、".join(detail.sales.flags))
                  for detail in report.details if detail.sales.flags), {8: QUANTITY, 9: AUDIT_MONEY})
    row = _table(sheet, row + 2, ("异常汇总 · 报表", "员工编号", "SA", "件数", "金额", "异常"),
           ((summary.name, entry.employee.number, entry.employee.name, entry.sales.quantity,
             entry.sales.amount, "、".join(entry.sales.flags))
            for summary in summaries
            for entry in chain(summary.rows, (EmployeeSales(Employee("", "Total"), summary.total),))
            if entry.sales.flags), {4: QUANTITY, 5: AUDIT_MONEY})
    ranked_brands = sum((summary.total for summary in rankings[:-1]), Sales())
    total = rankings[-1].total
    gap = Sales(total.quantity - ranked_brands.quantity, total.amount - ranked_brands.amount)
    other = _totals(detail for detail in included if detail.brand not in RANKING_BRANDS)
    _table(sheet, row + 2, ("排名核对", "件数", "金额", "说明"), (
        ("TOTAL", total.quantity, total.amount, "直接汇总纳入的全系列明细"),
        ("CL + PL + POLO", ranked_brands.quantity, ranked_brands.amount, "三个系列排名表合计"),
        ("其他系列", other.quantity, other.amount, "独立汇总其他系列明细"),
        ("TOTAL 与三系列差额", gap.quantity, gap.amount,
         "与其他系列一致" if gap == other else "与其他系列有差异"),
    ), {2: QUANTITY, 3: AUDIT_MONEY})


def build_workbook(report: RawReport, exclude_employee_ids: Iterable[str] = (),
                   *, period: Optional[tuple[date, date]] = None,
                   ranking_hidden_first_names: frozenset[str] = frozenset()) -> Workbook:
    """构建周报、排名、清洗明细和核对页，留给调用方保存。"""
    if period and period[0] > period[1]:
        raise ReportError("结束日期不能早于开始日期。")
    excluded = _excluded_ids(report, exclude_employee_ids)
    summaries = summarize(report, excluded)
    included = tuple(detail for detail in report.details if detail.employee.number not in excluded)
    employees = tuple(employee for employee in report.employees if employee.number not in excluded)
    rankings = _rankings(included, employees)
    workbook = Workbook()
    workbook.properties.title = REPORT_TITLE
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    _ranking_sheet(workbook, rankings, ranking_hidden_first_names)
    _lux_sheet(workbook, rankings, ranking_hidden_first_names)
    _weekly_sheet(workbook, summaries, period)
    pivot_sheet = workbook.create_sheet("Pivot Table")
    source = _cleaned_sheet(workbook, report, excluded)
    quantity_format = QUANTITY if any(detail.sales.quantity % 1 for detail in report.details) else INTEGER
    add_sales_pivot(pivot_sheet, source, quantity_format, MONEY)
    _audit_sheet(workbook, report, excluded, summaries, included, rankings)
    return workbook


def save_report(report: RawReport, destination: Union[str, Path],
                exclude_employee_ids: Iterable[str] = ()) -> Path:
    """保存新文件。如果目标已存在，保留已有文件。"""
    destination = Path(destination)
    if destination.suffix.lower() != ".xlsx":
        raise ReportError("输出文件名必须以 .xlsx 结尾。")
    if not destination.parent.is_dir():
        raise ReportError(f"找不到输出文件夹：{destination.parent}。请先创建文件夹。")
    if destination.exists():
        raise ReportError(f"输出文件已存在，请换一个文件名：{destination}")
    with TemporaryDirectory(dir=destination.parent) as temporary_dir:
        temporary_file = Path(temporary_dir) / destination.name
        build_workbook(report, exclude_employee_ids).save(temporary_file)
        try:
            link(temporary_file, destination)
        except FileExistsError as error:
            raise ReportError(f"输出文件已存在，请换一个文件名：{destination}") from error
    return destination


def main() -> int:
    parser = argparse.ArgumentParser(description=f"生成 {REPORT_TITLE}。")
    parser.add_argument("source", type=Path, help="原始 .xlsx 文件")
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--list-employees", action="store_true", help="列出员工编号和姓名")
    mode.add_argument("--output", type=Path, help="输出 .xlsx 文件路径（父目录需已存在）")
    parser.add_argument("--exclude", action="append", default=[], metavar="员工编号",
                        help="排除该员工，排除多名员工时可重复使用")
    args = parser.parse_args()
    try:
        report = parse_report(args.source)
        if args.list_employees:
            for employee in report.employees:
                print(f"{employee.number}\t{employee.name}")
        else:
            destination = save_report(report, args.output, args.exclude)
            print(f"已生成 {destination}")
    except (ReportError, OSError) as error:
        parser.exit(2, f"报表生成失败：{error}\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
