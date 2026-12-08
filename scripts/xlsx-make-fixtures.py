"""
Writes the .xlsx test fixtures in tests/fixtures/xlsx/ with openpyxl, an
independent writer, so the importer is tested against files it did not make.

Run: python3 -I scripts/xlsx-make-fixtures.py
(needs openpyxl 3.1 and Pillow; both small, both only for regenerating fixtures)

Each fixture is small and covers one part of the format. Parts openpyxl cannot
write (threaded comments, chartEx, dynamic arrays, encryption) are built by
scripts/xlsx-make-fixtures.mjs instead.
"""
import io
import os
import sys

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import (AreaChart, BarChart, BubbleChart, DoughnutChart, LineChart, PieChart, RadarChart,
                            Reference, ScatterChart, Series, StockChart)
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import (CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, Rule)
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break, ColBreak, RowBreak
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from openpyxl.worksheet.filters import AutoFilter, CustomFilter, CustomFilters, FilterColumn, Filters, Top10

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'tests', 'fixtures', 'xlsx')
os.makedirs(OUT, exist_ok=True)

MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun']


def save(wb, name):
    path = os.path.join(OUT, name)
    wb.save(path)
    print(f'{name}: {os.path.getsize(path)} bytes')


def revenue_block(ws, top=1):
    ws.cell(top, 1, 'Month')
    ws.cell(top, 2, 'Revenue')
    ws.cell(top, 3, 'Costs')
    ws.cell(top, 4, 'Margin')
    for i, month in enumerate(MONTHS):
        r = top + 1 + i
        ws.cell(r, 1, month)
        ws.cell(r, 2, 100 + i * 20)
        ws.cell(r, 3, 60 + i * 7)
        ws.cell(r, 4, f'=B{r}-C{r}')


def names():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Model'
    revenue_block(ws)
    ws['F1'] = 'Tax rate'
    ws['G1'] = 0.25
    other = wb.create_sheet('Inputs')
    other['A1'] = 0.1
    wb.defined_names['Revenue'] = DefinedName('Revenue', attr_text='Model!$B$2:$B$7')
    wb.defined_names['TaxRate'] = DefinedName('TaxRate', attr_text='Model!$G$1', comment='Corporate tax')
    wb.defined_names['GrossMargin'] = DefinedName('GrossMargin', attr_text='SUM(Model!$D$2:$D$7)/SUM(Model!$B$2:$B$7)')
    wb.defined_names['Secret'] = DefinedName('Secret', attr_text='Inputs!$A$1', hidden=True)
    wb.defined_names['AddTax'] = DefinedName('AddTax', attr_text='_xlfn.LAMBDA(_xlpm.x,_xlpm.x*(1+Model!$G$1))')
    # Sheet-scoped: the same name on two sheets.
    ws.defined_names['Local'] = DefinedName('Local', attr_text='Model!$A$1')
    other.defined_names['Local'] = DefinedName('Local', attr_text='Inputs!$A$1')
    ws.print_area = 'A1:D7'
    ws.print_title_rows = '1:1'
    ws['H1'] = '=SUM(Revenue)*TaxRate'
    save(wb, 'names.xlsx')


def conditional_formatting():
    wb = Workbook()
    ws = wb.active
    ws.title = 'CF'
    for r in range(1, 11):
        ws.cell(r, 1, r * 10 - 50)      # A: -40..50
        ws.cell(r, 2, ['apple', 'banana', 'cherry', 'apple pie', 'kiwi', 'banana', 'fig', 'grape', 'kiwi', 'lime'][r - 1])
        ws.cell(r, 3, r)
        ws.cell(r, 4, (r * 37) % 11)
        ws.cell(r, 5, r * 3)
        ws.cell(r, 6, r)
        ws.cell(r, 7, r * 2)
        ws.cell(r, 8, 11 - r)
    red = DifferentialStyle(font=Font(color='9C0006', bold=True), fill=PatternFill(bgColor='FFC7CE', fill_type='solid'))
    green = DifferentialStyle(fill=PatternFill(bgColor='C6EFCE', fill_type='solid'))
    ws.conditional_formatting.add('A1:A10', CellIsRule(operator='greaterThan', formula=['20'], fill=PatternFill(bgColor='FFC7CE', fill_type='solid'), font=Font(color='9C0006')))
    ws.conditional_formatting.add('A1:A10', CellIsRule(operator='between', formula=['-10', '10'], fill=PatternFill(bgColor='FFEB9C', fill_type='solid'), stopIfTrue=True))
    text_rule = Rule(type='containsText', operator='containsText', text='apple', dxf=red)
    text_rule.formula = ['NOT(ISERROR(SEARCH("apple",B1)))']
    ws.conditional_formatting.add('B1:B10', text_rule)
    ws.conditional_formatting.add('B1:B10', Rule(type='duplicateValues', dxf=green))
    ws.conditional_formatting.add('C1:C10', Rule(type='top10', rank=3, dxf=green))
    ws.conditional_formatting.add('C1:C10', Rule(type='top10', rank=20, percent=True, bottom=True, dxf=red))
    ws.conditional_formatting.add('D1:D10', Rule(type='aboveAverage', dxf=green))
    ws.conditional_formatting.add('D1:D10', Rule(type='aboveAverage', aboveAverage=False, dxf=red))
    ws.conditional_formatting.add('E1:E10', FormulaRule(formula=['MOD(E1,2)=0'], fill=PatternFill(bgColor='DDEBF7', fill_type='solid')))
    ws.conditional_formatting.add('F1:F10', ColorScaleRule(start_type='min', start_color='F8696B', end_type='max', end_color='63BE7B'))
    ws.conditional_formatting.add('G1:G10', ColorScaleRule(start_type='min', start_color='F8696B', mid_type='percentile', mid_value=50, mid_color='FFEB84', end_type='max', end_color='63BE7B'))
    ws.conditional_formatting.add('H1:H10', DataBarRule(start_type='min', end_type='max', color='638EC6', showValue=True))
    ws.conditional_formatting.add('C1:C10', IconSetRule('3Arrows', 'percent', [0, 33, 67]))
    ws.conditional_formatting.add('D1:D10', IconSetRule('5Rating', 'num', [0, 2, 4, 6, 8], reverse=True, showValue=False))
    ws.conditional_formatting.add('E1:E10', IconSetRule('4TrafficLights', 'percentile', [0, 25, 50, 75]))
    period = Rule(type='timePeriod', timePeriod='last7Days', dxf=green)
    period.formula = ['AND(TODAY()-FLOOR(I1,1)<=6,FLOOR(I1,1)<=TODAY())']
    ws.conditional_formatting.add('I1:I10', period)
    ws.conditional_formatting.add('B1:B10', Rule(type='uniqueValues', dxf=red))
    begins = Rule(type='beginsWith', operator='beginsWith', text='k', dxf=green)
    begins.formula = ['LEFT(B1,LEN("k"))="k"']
    ws.conditional_formatting.add('B1:B10', begins)
    blanks = Rule(type='containsBlanks', dxf=red)
    blanks.formula = ['LEN(TRIM(J1))=0']
    ws.conditional_formatting.add('J1:J10', blanks)
    save(wb, 'conditional-formatting.xlsx')


def validation():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Inputs'
    lists = wb.create_sheet('Lists')
    for i, region in enumerate(['North', 'South', 'East', 'West']):
        lists.cell(i + 1, 1, region)
    wb.defined_names['Regions'] = DefinedName('Regions', attr_text='Lists!$A$1:$A$4')
    dv = DataValidation(type='list', formula1='"Yes,No,Maybe"', allow_blank=True, showDropDown=False)
    dv.promptTitle = 'Answer'
    dv.prompt = 'Pick one'
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add('A1:A5')
    dv = DataValidation(type='list', formula1='Lists!$A$1:$A$4', errorStyle='warning', error='Not a region', errorTitle='Region', showErrorMessage=True)
    ws.add_data_validation(dv)
    dv.add('B1:B5')
    dv = DataValidation(type='list', formula1='Regions', showDropDown=True)  # showDropDown=True hides the arrow
    ws.add_data_validation(dv)
    dv.add('C1')
    dv = DataValidation(type='whole', operator='between', formula1='1', formula2='10', showErrorMessage=True, error='1 to 10', errorStyle='stop')
    ws.add_data_validation(dv)
    dv.add('D1:D5')
    dv = DataValidation(type='decimal', operator='greaterThan', formula1='0.5', errorStyle='information', showErrorMessage=True)
    ws.add_data_validation(dv)
    dv.add('E1:E5')
    dv = DataValidation(type='date', operator='greaterThanOrEqual', formula1='45292')
    ws.add_data_validation(dv)
    dv.add('F1:F5')
    dv = DataValidation(type='time', operator='lessThan', formula1='0.5')
    ws.add_data_validation(dv)
    dv.add('G1:G5')
    dv = DataValidation(type='textLength', operator='lessThanOrEqual', formula1='8', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add('H1:H5')
    dv = DataValidation(type='custom', formula1='AND(ISNUMBER(I1),I1>D1)')
    ws.add_data_validation(dv)
    dv.add('I1:I5')
    dv.add('K1:K2')
    dv = DataValidation(type='list', formula1='"TRUE,FALSE"')
    ws.add_data_validation(dv)
    dv.add('J1:J3')
    save(wb, 'validation.xlsx')


def comments():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Notes'
    ws['A1'] = 'Revenue'
    ws['A1'].comment = Comment('Source: FY24 budget pack', 'Ana Analyst', width=220, height=90)
    ws['B3'] = 42
    ws['B3'].comment = Comment('Check this number\nwith finance', 'Bob')
    second = wb.create_sheet('More')
    second['C5'] = 'x'
    second['C5'].comment = Comment('On another sheet', 'Ana Analyst')
    save(wb, 'comments.xlsx')


def hyperlinks():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Links'
    target = wb.create_sheet('Target Sheet')
    target['B2'] = 'here'
    wb.defined_names['Destination'] = DefinedName('Destination', attr_text="'Target Sheet'!$B$2")
    ws['A1'] = 'Example'
    ws['A1'].hyperlink = 'https://example.com/report?q=1'
    ws['A1'].hyperlink.tooltip = 'Open the report'
    ws['A2'] = 'Mail'
    ws['A2'].hyperlink = 'mailto:finance@example.com?subject=Budget'
    ws['A3'] = 'Go to target'
    ws['A3'].hyperlink = "#'Target Sheet'!B2"
    ws['A4'] = 'Go to name'
    ws['A4'].hyperlink = '#Destination'
    ws['A5'] = '=HYPERLINK("https://example.org","Formula link")'
    save(wb, 'hyperlinks.xlsx')


def tables():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sales'
    ws.append(['Region', 'Units', 'Price', 'Total'])
    rows = [['North', 10, 2.5], ['South', 7, 3.0], ['East', 12, 2.25], ['West', 5, 4.0]]
    for i, (region, units, price) in enumerate(rows):
        r = i + 2
        ws.append([region, units, price, f'=Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]'])
    ws.append(['Total', '=SUBTOTAL(109,Sales[Units])', None, '=SUBTOTAL(109,Sales[Total])'])
    table = Table(displayName='Sales', ref='A1:D6', totalsRowCount=1)
    table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True, showColumnStripes=False)
    table.tableColumns = [TableColumn(id=i + 1, name=n) for i, n in enumerate(['Region', 'Units', 'Price', 'Total'])]
    table.tableColumns[0].totalsRowLabel = 'Total'
    table.tableColumns[1].totalsRowFunction = 'sum'
    table.tableColumns[3].totalsRowFunction = 'sum'
    from openpyxl.worksheet.table import TableFormula
    table.tableColumns[3].calculatedColumnFormula = TableFormula(attr_text='Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]')
    table.autoFilter = AutoFilter(ref='A1:D5')
    ws.add_table(table)
    ws['F1'] = '=SUM(Sales[Total])'
    save(wb, 'tables.xlsx')


def filters():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Data'
    ws.append(['Name', 'Region', 'Amount'])
    data = [['A', 'North', 10], ['B', 'South', 50], ['C', 'North', 30], ['D', 'East', 70], ['E', 'West', 20], ['F', 'South', 90]]
    for row in data:
        ws.append(row)
    ws.auto_filter.ref = 'A1:C7'
    col = FilterColumn(colId=1, filters=Filters(filter=['North', 'South']))
    ws.auto_filter.filterColumn.append(col)
    col = FilterColumn(colId=2, customFilters=CustomFilters(_and=True, customFilter=[CustomFilter(operator='greaterThan', val='15'), CustomFilter(operator='lessThan', val='80')]))
    ws.auto_filter.filterColumn.append(col)
    ws.auto_filter.add_sort_condition('C2:C7', descending=True)
    # Rows the filter hides, as Excel would have saved them: East (70) is out by region, F (90) by amount.
    for r in (5, 6, 7):
        ws.row_dimensions[r].hidden = True
    other = wb.create_sheet('Top')
    other.append(['V'])
    for v in [5, 3, 9, 1, 7]:
        other.append([v])
    other.auto_filter.ref = 'A1:A6'
    other.auto_filter.filterColumn.append(FilterColumn(colId=0, top10=Top10(top=True, val=2)))
    save(wb, 'filters.xlsx')


def png(color, size=(40, 30)):
    from PIL import Image as PILImage
    buffer = io.BytesIO()
    PILImage.new('RGB', size, color).save(buffer, format='PNG')
    buffer.seek(0)
    return buffer


def images():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Pictures'
    ws['A1'] = 'Logo below'
    img = Image(png((200, 30, 30), (80, 40)))
    img.anchor = 'B3'  # one-cell anchor
    ws.add_image(img)
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    img = Image(png((30, 120, 200), (60, 60)))
    anchor = TwoCellAnchor()
    anchor._from = AnchorMarker(col=4, colOff=0, row=1, rowOff=0)
    anchor.to = AnchorMarker(col=6, colOff=0, row=5, rowOff=0)
    img.anchor = anchor
    ws.add_image(img)
    save(wb, 'images.xlsx')


def charts():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Model'
    revenue_block(ws)
    for r in range(2, 8):
        ws.cell(r, 4).value = ws.cell(r, 2).value - ws.cell(r, 3).value
    cats = Reference(ws, min_col=1, min_row=2, max_row=7)
    data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=7)

    bar = BarChart()
    bar.type = 'col'
    bar.grouping = 'clustered'
    bar.title = 'Revenue'
    bar.y_axis.title = 'EUR k'
    bar.x_axis.title = 'Month'
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.legend.position = 't'
    bar.dataLabels = DataLabelList()
    bar.dataLabels.showVal = True
    ws.add_chart(bar, 'F2')

    stacked = BarChart()
    stacked.type = 'bar'
    stacked.grouping = 'percentStacked'
    stacked.overlap = 100
    stacked.title = 'Mix'
    stacked.add_data(data, titles_from_data=True)
    stacked.set_categories(cats)
    ws.add_chart(stacked, 'F20')

    line = LineChart()
    line.title = 'Trend'
    line.add_data(Reference(ws, min_col=2, min_row=1, max_row=7), titles_from_data=True)
    line.set_categories(cats)
    line.series[0].graphicalProperties.line.solidFill = 'FF0000'
    line.series[0].smooth = True
    ws.add_chart(line, 'N2')

    pie = PieChart()
    pie.title = 'Costs'
    pie.add_data(Reference(ws, min_col=3, min_row=1, max_row=7), titles_from_data=True)
    pie.set_categories(cats)
    ws.add_chart(pie, 'N20')

    dough = DoughnutChart()
    dough.add_data(Reference(ws, min_col=3, min_row=1, max_row=7), titles_from_data=True)
    dough.set_categories(cats)
    dough.holeSize = 60
    ws.add_chart(dough, 'V2')

    scatter = ScatterChart()
    scatter.title = 'Cost vs revenue'
    xs = Reference(ws, min_col=2, min_row=2, max_row=7)
    ys = Reference(ws, min_col=3, min_row=1, max_row=7)
    s = Series(ys, xs, title_from_data=True)
    s.marker.symbol = 'circle'
    s.graphicalProperties.line.noFill = True
    scatter.series.append(s)
    ws.add_chart(scatter, 'V20')

    area = AreaChart()
    area.grouping = 'stacked'
    area.add_data(data, titles_from_data=True)
    area.set_categories(cats)
    ws.add_chart(area, 'F38')

    radar = RadarChart()
    radar.type = 'filled'
    radar.add_data(data, titles_from_data=True)
    radar.set_categories(cats)
    ws.add_chart(radar, 'N38')

    bubble = BubbleChart()
    bs = Series(values=Reference(ws, min_col=3, min_row=2, max_row=7), xvalues=Reference(ws, min_col=2, min_row=2, max_row=7),
                zvalues=Reference(ws, min_col=4, min_row=2, max_row=7), title='Bubbles')
    bubble.series.append(bs)
    ws.add_chart(bubble, 'V38')

    # Combo: revenue columns with margin as a line on a secondary axis.
    combo = BarChart()
    combo.add_data(Reference(ws, min_col=2, min_row=1, max_row=7), titles_from_data=True)
    combo.set_categories(cats)
    combo.title = 'Revenue and margin'
    margin = LineChart()
    margin.add_data(Reference(ws, min_col=4, min_row=1, max_row=7), titles_from_data=True)
    margin.y_axis.axId = 200
    margin.y_axis.title = 'Margin'
    margin.y_axis.crosses = 'max'
    combo += margin
    ws.add_chart(combo, 'F56')

    stock_sheet = wb.create_sheet('Stock')
    stock_sheet.append(['Date', 'Open', 'High', 'Low', 'Close'])
    for i, (o, h, l, c) in enumerate([(10, 12, 9, 11), (11, 13, 10, 12), (12, 12.5, 10.5, 11), (11, 14, 11, 13.5)]):
        stock_sheet.append([f'D{i + 1}', o, h, l, c])
    stock = StockChart()
    stock.add_data(Reference(stock_sheet, min_col=2, max_col=5, min_row=1, max_row=5), titles_from_data=True)
    stock.set_categories(Reference(stock_sheet, min_col=1, min_row=2, max_row=5))
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.updown_bars import UpDownBars
    stock.hiLowLines = ChartLines()
    stock.upDownBars = UpDownBars()
    for series in stock.series:
        series.graphicalProperties.line.noFill = True
    stock_sheet.add_chart(stock, 'G2')
    save(wb, 'charts.xlsx')


def outline():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Outline'
    ws.append(['Item', 'Q1', 'Q2', 'Q3', 'Q4', 'Year'])
    for i in range(1, 9):
        ws.append([f'Line {i}', i, i * 2, i * 3, i * 4, f'=SUM(B{i + 1}:E{i + 1})'])
    ws.append(['Total', '=SUM(B2:B9)', '=SUM(C2:C9)', '=SUM(D2:D9)', '=SUM(E2:E9)', '=SUM(F2:F9)'])
    ws.row_dimensions.group(2, 9, outline_level=1)
    ws.row_dimensions.group(3, 4, outline_level=2, hidden=True)
    ws.column_dimensions.group('B', 'E', outline_level=1, hidden=True)
    ws.sheet_properties.outlinePr.summaryBelow = True
    ws.sheet_properties.outlinePr.summaryRight = True
    # Excel marks the row after a collapsed group (the summary row) as collapsed.
    ws.row_dimensions[5].collapsed = True
    ws.column_dimensions['F'].collapsed = True
    save(wb, 'outline.xlsx')


def protection():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Locked'
    ws['A1'] = 'Locked'
    ws['B1'] = 'Input here'
    from openpyxl.styles import Protection
    ws['B1'].protection = Protection(locked=False)
    ws['C1'] = '=B1*2'
    ws['C1'].protection = Protection(locked=True, hidden=True)
    ws.protection.sheet = True
    ws.protection.password = 'secret'
    ws.protection.formatColumns = False
    ws.protection.sort = False
    ws.protection.autoFilter = False
    wb.security = WorkbookProtection(workbookPassword='book', lockStructure=True)
    open_sheet = wb.create_sheet('Open')
    open_sheet['A1'] = 'not protected'
    save(wb, 'protection.xlsx')


def print_settings():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Report'
    for r in range(1, 61):
        ws.append([f'Row {r}', r, r * 2, r * 3])
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.8
    ws.page_margins.bottom = 0.8
    ws.page_margins.header = 0.3
    ws.page_margins.footer = 0.3
    ws.oddHeader.center.text = '&BQuarterly report'
    ws.oddFooter.right.text = 'Page &P of &N'
    ws.print_options.gridLines = True
    ws.print_options.headings = True
    ws.print_options.horizontalCentered = True
    ws.print_area = 'A1:D60'
    ws.print_title_rows = '1:1'
    ws.print_title_cols = 'A:A'
    ws.row_breaks.append(Break(id=30))
    ws.col_breaks.append(Break(id=2))
    other = wb.create_sheet('Scaled')
    other['A1'] = 'x'
    other.page_setup.scale = 75
    other.page_setup.paperSize = ws.PAPERSIZE_LETTER
    save(wb, 'print.xlsx')


def view_and_theme():
    wb = Workbook()
    ws = wb.active
    ws.title = 'First'
    ws['A1'] = 'Accent cell'
    # Theme colour slot 4 (accent1) at 40% lighter, as Excel's palette writes it.
    from openpyxl.styles.colors import Color
    ws['A1'].fill = PatternFill(fill_type='solid', fgColor=Color(theme=4, tint=0.3999755851924192))
    ws['A2'] = 'Dark text'
    ws['A2'].font = Font(color=Color(theme=1))
    second = wb.create_sheet('Second')
    second['C3'] = 'selected'
    second.sheet_view.zoomScale = 150
    second.sheet_view.showRowColHeaders = False
    second.sheet_view.showGridLines = False
    second.sheet_view.selection[0].activeCell = 'C3'
    second.sheet_view.selection[0].sqref = 'C3'
    wb.active = 1
    wb.calculation.calcMode = 'manual'
    wb.calculation.iterate = True
    wb.calculation.iterateCount = 50
    wb.calculation.iterateDelta = 0.01
    wb.calculation.refMode = 'R1C1'
    save(wb, 'view.xlsx')


def rich_text():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Rich'
    ws['A1'] = CellRichText(['Plain ', TextBlock(InlineFont(b=True, color='FF0000'), 'bold red'), ' and ', TextBlock(InlineFont(i=True, sz=14, rFont='Georgia'), 'italic big')])
    ws['A2'] = 'Just text'
    ws['A2'].alignment = Alignment(wrap_text=True)
    save(wb, 'rich-text.xlsx')


def what_if():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Plan'
    ws['A1'] = 'Price'
    ws['B1'] = 10
    ws['A2'] = 'Units'
    ws['B2'] = 100
    ws['A3'] = 'Revenue'
    ws['B3'] = '=B1*B2'
    save(wb, 'what-if.xlsx')


def chartex_base():
    """Data for the hand-made chartEx fixture (scripts/xlsx-make-fixtures.mjs adds the charts)."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Data'
    ws.append(['Step', 'Amount', 'Scores A', 'Scores B'])
    rows = [['Start', 100, 3, 7], ['Sales', 40, 5, 8], ['Costs', -25, 4, 9], ['Tax', -10, 8, 6], ['Other', 5, 6, 5], ['End', 110, 7, 10]]
    for row in rows:
        ws.append(row)
    save(wb, 'chartex-base.xlsx')


if __name__ == '__main__':
    chartex_base()
    names()
    conditional_formatting()
    validation()
    comments()
    hyperlinks()
    tables()
    filters()
    images()
    charts()
    outline()
    protection()
    print_settings()
    view_and_theme()
    rich_text()
    what_if()
    sys.exit(0)
