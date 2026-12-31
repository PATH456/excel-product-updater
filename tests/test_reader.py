"""Workbook parsing and validation tests that do not need a database."""
from decimal import Decimal
from io import BytesIO
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import SimpleTestCase

from excel_product_updater.services import excel_prices as service
from .helpers import make_workbook


class ReaderTests(SimpleTestCase):
    def test_blank_product_name_is_allowed(self):
        """Accept a blank name because products are matched by code, not by name."""
        _, rows = service.read_workbook(make_workbook([('A1', None, 100)]))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['code'], 'A1')
        self.assertEqual(rows[0]['source']['name'], '')
        self.assertEqual(rows[0]['price'], Decimal('100'))
        self.assertEqual(rows[0]['error'], '')

    def test_code_normalization(self):
        """Ignore case, spaces, and hyphens while keeping meaningful code differences."""
        self.assertEqual(service.normalize_code(' a- b\t01/GL '), 'AB01/GL')
        self.assertNotEqual(service.normalize_code('A-1-A'), service.normalize_code('A-1-A2'))
        self.assertNotEqual(service.normalize_code('00123'), service.normalize_code(123))
        self.assertNotEqual(service.normalize_code('A/1'), service.normalize_code('A.1'))
        self.assertNotEqual(service.normalize_code('A–1'), service.normalize_code('A-1'))

    def test_numeric_and_text_price_convention(self):
        """Accept exact-cent prices with trailing zeros; reject grouping and rounding."""
        for value in ['15000', '15000.00', '0.10', '100.0000', '15.000', '200.0000',
                      '1.2300', ' .50 ', '1.', '+1', 125.5, 15.000, 0, Decimal('9999999999.99')]:
            with self.subTest(value=value):
                self.assertEqual(service.parse_price(value), Decimal(str(value)))
        for value in ['1,000', '1 000', '1e3', '-1', -1, 'NaN', float('nan'), float('inf'), 'Infinity', None, True, '1.001', 1.001, '10000000000', '=1+1']:
            with self.subTest(value=value), self.assertRaises(ValueError):
                service.parse_price(value)

    def test_headers_extra_columns_first_sheet_and_original_rows(self):
        """Find reordered headers on the first sheet and keep the original row details."""
        upload = make_workbook(
            [(100, 'Context', ' 001-23 ', 'extra'), (None, None, None, None)],
            headers=(' Price ', 'PRODUCT   NAME', 'Product Code', 'Other'),
            second_sheet=True,
        )
        sheet, rows = service.read_workbook(upload)
        self.assertEqual(sheet, 'Sheet')
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['source']['row'], 2)
        self.assertEqual(rows[0]['source']['code'], ' 001-23 ')
        self.assertEqual(rows[0]['code'], '00123')
        self.assertEqual(rows[0]['price'], Decimal('100'))

    def test_extra_column_only_row_is_not_entirely_blank(self):
        """Keep rows with notes in extra columns so missing product details can be reviewed."""
        _, rows = service.read_workbook(make_workbook([(None, None, None, 'note')], headers=(*service.HEADERS, 'Other')))
        self.assertEqual(len(rows), 1)
        self.assertEqual(service.classify_rows(rows, {})[0].outcome, 'review')

    def test_formulas_and_invalid_code_types_are_row_errors(self):
        """Flag formulas, fractional codes, and boolean codes as row errors."""
        _, rows = service.read_workbook(make_workbook([
            ('A1', 'Context', '=1+1'), ('=1+1', 'Context', 100),
            (1.5, 'Context', 100), (True, 'Context', 100),
        ]))
        self.assertTrue(all(row['error'] for row in rows))
        self.assertIn('Paste Special', rows[0]['error'])

    def test_numeric_display_format_uses_underlying_value(self):
        """Read stored cell values even when Excel displays leading zeros or separators."""
        from openpyxl import Workbook
        book = Workbook()
        book.active.append(service.HEADERS)
        book.active.append([123, 'Numeric code', 15000])
        book.active['A2'].number_format = '00000'
        book.active['C2'].number_format = '#,##0.00'
        stream = BytesIO()
        book.save(stream)
        book.close()
        _, rows = service.read_workbook(SimpleUploadedFile('test.xlsx', stream.getvalue()))
        self.assertEqual(rows[0]['code'], '123')
        self.assertEqual(rows[0]['price'], Decimal('15000'))

    def test_invalid_workbooks_and_headers(self):
        """Reject unreadable files and missing, repeated, or late headers."""
        cases = [
            SimpleUploadedFile('bad.xlsx', b'not Excel'),
            SimpleUploadedFile('empty.xlsx', b''),
            make_workbook([('A', 'A', 10)], filename='prices.xls'),
            make_workbook([]),
            make_workbook([('A', 10)], headers=('Product Code', 'Price')),
            make_workbook([('A', 'A', 10, 10)], headers=(*service.HEADERS, 'Price')),
        ]
        for upload in cases:
            with self.subTest(name=upload.name), self.assertRaises(service.WorkbookError):
                service.read_workbook(upload)

    def test_headers_must_be_in_first_row(self):
        """Reject title, blank, or incomplete first rows even if valid headers follow."""
        for first_row in [('Catalog title',), (None,), ('Product Code', 'Product Name')]:
            with self.subTest(first_row=first_row):
                upload = make_workbook([('A1', 'A', 100)], title_rows=[first_row])
                with self.assertRaisesMessage(service.WorkbookError, 'The first row must contain'):
                    service.read_workbook(upload)

    def test_file_decompressed_archive_row_and_column_limits(self):
        """Reject workbooks that exceed any upload, archive, row, or column limit."""
        # Lower each limit so small workbooks can exercise the rejection paths.
        limits = [('MAX_FILE_BYTES', 1), ('MAX_UNCOMPRESSED_BYTES', 1), ('MAX_ARCHIVE_ENTRIES', 1), ('MAX_ROWS', 1), ('MAX_COLUMNS', 2)]
        for setting, limit in limits:
            with self.subTest(setting=setting), patch.object(service, setting, limit), self.assertRaises(service.WorkbookError):
                service.read_workbook(make_workbook([('A', 'A', 10), ('B', 'B', 20)]))
        with patch.object(service, 'MAX_ROWS', 1), self.assertRaises(service.WorkbookError):
            service.read_workbook(make_workbook([('A', 'A', 10), (), ('B', 'B', 20)]))
        with self.assertRaises(service.WorkbookError):
            service.read_workbook(make_workbook([tuple(['A', 'A', 10] + [None] * 97 + ['overflow'])]))

    def test_false_sheet_dimensions_cannot_hide_out_of_bounds_cells(self):
        """Reject cells beyond the limits even if the sheet claims a smaller size."""
        source = make_workbook([tuple(['A', 'A', 10] + [None] * 97 + ['overflow'])])
        stream = BytesIO()
        with ZipFile(source) as original, ZipFile(stream, 'w', ZIP_DEFLATED) as edited:
            for item in original.infolist():
                content = original.read(item.filename)
                if item.filename == 'xl/worksheets/sheet1.xml':
                    import re
                    # Make the reported range smaller while leaving the actual cells intact.
                    content = re.sub(rb'<dimension[^>]*/>', b'<dimension ref="A1:C2"/>', content)
                edited.writestr(item.filename, content)
        with self.assertRaises(service.WorkbookError):
            service.read_workbook(SimpleUploadedFile('false.xlsx', stream.getvalue()))

    def test_renamed_macros_and_unsafe_xml_are_rejected(self):
        """Reject disguised macros, unsafe XML, and oversized sheets with unusual filenames."""
        for mode in ['macro', 'entity', 'relocated-wide-sheet']:
            rows = [('A1', 'A', 10)]
            if mode == 'relocated-wide-sheet':
                rows = [tuple(['A', 'A', 10] + [None] * 97 + ['overflow'])]
            source = make_workbook(rows)
            stream = BytesIO()
            with ZipFile(source) as original, ZipFile(stream, 'w', ZIP_DEFLATED) as edited:
                for item in original.infolist():
                    name = item.filename
                    content = original.read(name)
                    if mode == 'macro' and name == '[Content_Types].xml':
                        content = content.replace(
                            b'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
                            b'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
                        )
                        content += b'<!-- application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml -->'
                    if mode == 'entity' and name == 'xl/worksheets/sheet1.xml':
                        content = b'<!DOCTYPE worksheet [<!ENTITY demo "unsafe">]>' + content
                    if mode == 'relocated-wide-sheet':
                        content = content.replace(b'/xl/worksheets/sheet1.xml', b'/xl/unusual.part')
                        if name == 'xl/worksheets/sheet1.xml':
                            name = 'xl/unusual.part'
                    edited.writestr(name, content)
            with self.subTest(mode=mode), self.assertRaises(service.WorkbookError):
                service.read_workbook(SimpleUploadedFile('renamed.xlsx', stream.getvalue()))

    def test_ambiguous_database_candidates_require_review(self):
        """Require review when one spreadsheet code matches more than one product."""
        _, rows = service.read_workbook(make_workbook([('A1', 'A', 20)]))
        result = service.classify_rows(rows, {'A1': [{'pk': 1}, {'pk': 2}]})[0]
        self.assertEqual(result.outcome, 'review')
        self.assertIsNone(result.product_id)
