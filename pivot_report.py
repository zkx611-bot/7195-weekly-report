"""Write a worksheet-backed native Excel PivotTable using openpyxl 3.1.5."""
from decimal import Decimal
from uuid import uuid4
from xml.etree.ElementTree import Element

from openpyxl.pivot.cache import (
    CacheDefinition, CacheField, CacheSource, Missing, Number,
    SharedItems, Text, WorksheetSource,
)
from openpyxl.pivot.fields import Index
from openpyxl.pivot.record import Record, RecordList
from openpyxl.pivot.table import (
    DataField, FieldItem, Location, PageField, PivotField, PivotTableStyle,
    RowColField, RowColItem, TableDefinition,
)
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE, BUILTIN_FORMATS_MAX_SIZE
from openpyxl.worksheet.table import Table
from openpyxl.xml.constants import SHEET_MAIN_NS
from openpyxl.xml import LXML
from openpyxl.xml.functions import fromstring


SOURCE_TABLE = "SalesPivotSource"
FILTER_FIELDS = ("Department", "Brand", "Class", "男女装")
SA_FIELD = "SA"
MEASURES = (("Net Sales 件数", "销售数量"), ("Net Sales 金额", "销售金额"))


class NativePivotDefinition(TableDefinition):
    """Excel locates the cache via cacheId and the part relationship."""

    # The relationship on the part is valid, but CT_PivotTableDefinition has no r:id.
    __attrs__ = tuple(name for name in TableDefinition.__attrs__ if name != "id")
    __nested__ = TableDefinition.__nested__
    __elements__ = TableDefinition.__elements__

    def to_tree(self):
        tree = super().to_tree()
        # Keep the same compact worksheet-pivot attributes emitted by Excel for Mac.
        attributes = {
            "name", "cacheId", "dataCaption",
            "createdVersion", "updatedVersion", "minRefreshableVersion", "useAutoFormatting",
            "itemPrintTitles", "indent", "outline", "outlineData", "multipleFieldFilters",
            "applyNumberFormats", "applyBorderFormats", "applyFontFormats", "applyPatternFormats",
            "applyAlignmentFormats", "applyWidthHeightFormats",
        }
        for field in tree.find("pivotFields"):
            for attr in tuple(field.attrib):
                if attr not in {"axis", "dataField", "numFmtId", "showAll"}:
                    del field.attrib[attr]
            for item in field.iter("item"):
                if item.get("t") == "data":
                    del item.attrib["t"]
                item.attrib.pop("sd", None)
        for item in (*tree.find("rowItems"), *tree.find("colItems")):
            for attr, default in (("t", "data"), ("r", "0"), ("i", "0")):
                if item.get(attr) == default:
                    del item.attrib[attr]
            for index in item:
                if index.get("v") == "0":
                    del index.attrib["v"]
        for field in tree.find("dataFields"):
            field.attrib.pop("subtotal", None)  # The SpreadsheetML default is sum.
            field.attrib.pop("showDataAs", None)
        uid = f"{{{str(self.revision_uid).upper()}}}"
        mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        xr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
        if LXML:
            compatible = fromstring(f'<pivotTableDefinition xmlns="{SHEET_MAIN_NS}" '
                                    f'xmlns:mc="{mc}" mc:Ignorable="xr" '
                                    f'xmlns:xr="{xr}" xr:uid="{uid}"/>')
        else:
            # ElementTree would rename the prefix named in mc:Ignorable on reserialization.
            compatible = Element("pivotTableDefinition", {
                "xmlns": SHEET_MAIN_NS, "xmlns:mc": mc, "mc:Ignorable": "xr",
                "xmlns:xr": xr, "xr:uid": uid,
            })
        compatible.attrib.update({attr: value for attr, value in tree.attrib.items() if attr in attributes})
        compatible.extend(list(tree))
        return compatible


def _cache_for(headers, rows):
    fields, indexes = [], []
    for column, header in enumerate(headers):
        values = [row[column] for row in rows]
        numeric = header == "原表行号" or header in {field for field, _ in MEASURES}
        if numeric:
            shared = SharedItems(containsString=False, containsSemiMixedTypes=False,
                                 containsNumber=True,
                                 containsInteger=all(value % 1 == 0 for value in values),
                                 minValue=min(values, default=None), maxValue=max(values, default=None))
            indexes.append(None)
        elif header in (SA_FIELD, *FILTER_FIELDS):
            items = dict.fromkeys(value or None for value in values)
            indexes.append({value: i for i, value in enumerate(items)})
            shared = SharedItems(_fields=[Missing() if value is None else Text(v=value) for value in items],
                                 containsBlank=True if None in items else None)
        else:
            indexes.append(None)
            shared = SharedItems(containsBlank=True if any(not value for value in values) else None)
        fields.append(CacheField(name=header, sharedItems=shared))

    def cache_value(value, lookup):
        if lookup is not None:
            return Index(v=lookup[value or None])
        if isinstance(value, (int, Decimal)):
            return Number(v=value)
        return Text(v=value) if value else Missing()

    cache = CacheDefinition(
        cacheSource=CacheSource(type="worksheet", worksheetSource=WorksheetSource(name=SOURCE_TABLE)),
        cacheFields=fields, recordCount=len(rows), saveData=True, enableRefresh=True,
        refreshOnLoad=False, missingItemsLimit=0, createdVersion=8,
        refreshedVersion=8, minRefreshableVersion=3,
    )
    cache.records = RecordList(r=[
        Record(_fields=[cache_value(value, lookup) for value, lookup in zip(row, indexes)])
        for row in rows
    ])
    return cache, indexes


def _number_format_id(workbook, code):
    if code in BUILTIN_FORMATS_REVERSE:
        return BUILTIN_FORMATS_REVERSE[code]
    # Keep the PivotTable data-field format in the same registry as cell styles.
    return BUILTIN_FORMATS_MAX_SIZE + workbook._number_formats.add(code)


def add_sales_pivot(sheet, source, quantity_format, money_format):
    """Link the PivotTable and its typed cache to every Cleaned Data record."""
    source.add_table(Table(displayName=SOURCE_TABLE, ref=source.dimensions))
    header, *rows = source.values
    fields = {name: i for i, name in enumerate(header)}
    sa = fields[SA_FIELD]
    filters = [fields[name] for name in FILTER_FIELDS]
    measures = [fields[name] for name, _ in MEASURES]
    formats = (quantity_format, money_format)
    cache, indexes = _cache_for(header, rows)

    # SpreadsheetML stores an initial view in sheet cells alongside the real PivotTable.
    # Excel recomputes this view from the source/cache when filters or field axes change.
    initial_view = {}
    grand = [Decimal(0), Decimal(0)]
    for row in rows:
        totals = initial_view.setdefault(row[sa], [Decimal(0), Decimal(0)])
        for i, column in enumerate(measures):
            totals[i] += row[column]
            grand[i] += row[column]
    names = sorted(initial_view, key=lambda name: (name.casefold(), name))
    pivot_fields = [PivotField(showAll=False) for _ in header]
    pivot_fields[sa] = PivotField(axis="axisRow", showAll=False,
                                  sortType="ascending",
                                  items=[*(FieldItem(x=indexes[sa][name]) for name in names),
                                         FieldItem(t="default")])
    for column in filters:
        pivot_fields[column] = PivotField(axis="axisPage", showAll=False,
                                          items=[*(FieldItem(x=i) for i in range(len(indexes[column]))),
                                                 FieldItem(t="default")])
    format_ids = [_number_format_id(sheet.parent, fmt) for fmt in formats]
    for column, fmt_id in zip(measures, format_ids):
        pivot_fields[column] = PivotField(dataField=True, showAll=False, numFmtId=fmt_id)

    header_row = len(filters) + 2
    last_row = header_row + len(names) + 1
    pivot = NativePivotDefinition(
        name="StoreSalesPivot", cacheId=1, dataCaption="值",
        createdVersion=8, updatedVersion=8, minRefreshableVersion=3, applyWidthHeightFormats=True,
        useAutoFormatting=True, itemPrintTitles=True, indent=0, outline=True, outlineData=True,
        location=Location(ref=f"A{header_row}:C{last_row}", firstHeaderRow=0,
                          firstDataRow=1, firstDataCol=1, rowPageCount=len(filters), colPageCount=1),
        pivotFields=pivot_fields, rowFields=[RowColField(x=sa)],
        rowItems=[*(RowColItem(x=[Index(v=i)]) for i in range(len(names))),
                  RowColItem(t="grand", x=[Index()])],
        # Excel uses a synthetic Values axis when there is more than one measure.
        colFields=[RowColField(x=-2)],
        colItems=[RowColItem(i=i, x=[Index(v=i)]) for i in range(len(measures))],
        pageFields=[PageField(fld=column, hier=-1) for column in filters],
        dataFields=[DataField(name=label, fld=column, subtotal="sum",
                              baseField=0, baseItem=0, numFmtId=fmt_id)
                    for (_, label), column, fmt_id in zip(MEASURES, measures, format_ids)],
        pivotTableStyleInfo=PivotTableStyle(name="PivotStyleLight16", showRowHeaders=True,
                                           showColHeaders=True, showRowStripes=False, showLastColumn=True),
    )
    pivot.revision_uid = uuid4()
    pivot.cache = cache
    sheet.add_pivot(pivot)
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 25
    sheet.column_dimensions["B"].width = 15
    sheet.column_dimensions["C"].width = 20
    for row, name in enumerate(FILTER_FIELDS, 1):
        sheet.cell(row, 1, name)
        sheet.cell(row, 2, "(全部)")
    for column, label in enumerate((SA_FIELD, *(label for _, label in MEASURES)), 1):
        cell = sheet.cell(header_row, column, label)
        cell.fill = PatternFill("solid", fgColor="E4EDF6")
        cell.font = Font(bold=True, color="182C47")
    for row, (name, totals) in enumerate([*((name, initial_view[name]) for name in names),
                                         ("总计", grand)], header_row + 1):
        sheet.cell(row, 1, name).data_type = "s"
        for column, (value, fmt) in enumerate(zip(totals, formats), 2):
            sheet.cell(row, column, value).number_format = fmt
        if row == last_row:
            for column in range(1, 4):
                sheet.cell(row, column).font = Font(bold=True, color="182C47")
