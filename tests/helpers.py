from io import BytesIO

from django.core.files.uploadedfile import SimpleUploadedFile
from openpyxl import Workbook


def make_workbook(rows, headers=('Product Code', 'Product Name', 'Price'), title_rows=(), filename='prices.xlsx', second_sheet=False):
    workbook = Workbook()
    sheet = workbook.active
    for row in title_rows:
        sheet.append(list(row))
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    if second_sheet:
        workbook.create_sheet('Ignored').append(['No headers here'])
    stream = BytesIO()
    workbook.save(stream)
    workbook.close()
    return SimpleUploadedFile(filename, stream.getvalue())
