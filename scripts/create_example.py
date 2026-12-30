"""Regenerate the checked-in synthetic workbook; no database access required."""
from pathlib import Path
from openpyxl import Workbook


def main():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Demo prices'
    sheet.append(['Synthetic example — no real business data'])
    sheet.append(['Product Code', 'Product Name', 'Price', 'Notes'])
    for row in [
        ['DEMO-TV100-A', 'Demo television', 429, 'Updated after seed_demo'],
        [' demo tv100 a ', 'Same normalized code', 429, 'Equal duplicate; one result'],
        ['DEMO-TV100-A2', 'Demo television plus', 499, 'Unchanged after seed_demo'],
        ['00123', 'Demo leading-zero accessory', 24.50, 'Code is text'],
        ['DEMO-FAN20', 'Demo fan', 0, 'Skipped: zero'],
        ['UNKNOWN-99', 'No matching product', 100, 'Skipped: unknown'],
        ['', 'Missing code', 15, 'Needs review'],
        ['INVALID-PRICE', 'Ambiguous price text', '15.000', 'Needs review; use 15000'],
    ]:
        sheet.append(row)
    sheet.freeze_panes = 'A3'
    for name, width in [('A', 28), ('B', 35), ('C', 15), ('D', 45)]:
        sheet.column_dimensions[name].width = width
    path = Path(__file__).resolve().parent.parent / 'examples' / 'demo_prices.xlsx'
    workbook.save(path)
    workbook.close()
    print(path)


if __name__ == '__main__':
    main()
