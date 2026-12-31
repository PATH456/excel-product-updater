"""Regenerate the styled catalog workbook from the bundled database snapshot."""
import json
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parent.parent


def main():
    products = json.loads(
        (ROOT / 'excel_product_updater' / 'demo_products.json').read_text(encoding='utf-8')
    )
    workbook = Workbook()
    workbook.properties.title = 'Electronics product price catalog'
    workbook.properties.description = '100 real catalog products; database snapshot prices in VND.'
    sheet = workbook.active
    sheet.title = 'Demo prices'
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = '167D9A'
    sheet.append(['Product Code', 'Product Name', 'Model Number', 'Price', 'Currency'])
    for product in products:
        sheet.append([
            product['code'], product['name'], product['model_number'],
            Decimal(product['price']), 'VND',
        ])
    table = Table(displayName='ElectronicsCatalog', ref=f'A1:E{sheet.max_row}')
    table.tableStyleInfo = TableStyleInfo(
        name='TableStyleMedium2', showRowStripes=True, showColumnStripes=False,
        showFirstColumn=False, showLastColumn=False,
    )
    sheet.add_table(table)
    for cell in sheet[1]:
        cell.font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='12344D')
        cell.alignment = Alignment(vertical='center')
    sheet.row_dimensions[1].height = 34
    for row in sheet.iter_rows(min_row=2):
        sheet.row_dimensions[row[0].row].height = 38
        for cell in row:
            cell.font = Font(name='Calibri', size=11, color='243746')
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        for cell in (row[0], row[2]):
            cell.number_format = '@'
        row[3].number_format = '#,##0.00 "VND"'
        row[3].font = Font(name='Calibri', size=11, bold=True, color='126782')
        row[3].alignment = Alignment(horizontal='right', vertical='center')
        row[4].alignment = Alignment(horizontal='center', vertical='center')
    sheet.freeze_panes = 'C2'
    for column, width in [('A', 28), ('B', 78), ('C', 30), ('D', 24), ('E', 13)]:
        sheet.column_dimensions[column].width = width
    sheet.print_title_rows = '1:1'
    sheet.print_options.horizontalCentered = True
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.print_area = table.ref
    sheet.oddHeader.center.text = 'Electronics catalog — 100 products'
    sheet.oddFooter.left.text = 'Database snapshot prices • VND'
    sheet.oddFooter.right.text = 'Page &P of &N'
    path = ROOT / 'examples' / 'demo_prices.xlsx'
    workbook.save(path)
    workbook.close()
    print(path)


if __name__ == '__main__':
    main()
