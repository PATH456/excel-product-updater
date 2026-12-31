from datetime import timedelta
from decimal import Decimal
from io import StringIO
from unittest.mock import patch
from uuid import uuid4
from zipfile import ZipFile, ZIP_DEFLATED
from io import BytesIO

from django.contrib.auth import get_user_model
from django.core.exceptions import ValidationError
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.db import IntegrityError, transaction
from django.test import SimpleTestCase, TestCase
from django.test.utils import CaptureQueriesContext
from django.db import connection
from django.utils import timezone

from excel_product_updater.models import PriceImport, PriceImportResult, Product
from excel_product_updater.services import excel_prices as service
from .helpers import make_workbook


class ReaderTests(SimpleTestCase):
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


class ImportTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        """Create shared starting data; Django isolates database changes between tests."""
        cls.user = get_user_model().objects.create_user(username='import-staff', is_staff=True)

    def product(self, code='A-1', price='100.00'):
        """Create a product with predictable defaults for import assertions."""
        return Product.objects.create(code=code, name='Synthetic ' + code, price=price)

    def run_import(self, rows, request_id=None):
        """Import sample rows as staff, using a new request ID unless testing a retry."""
        return service.import_prices(make_workbook(rows), self.user, request_id or uuid4())

    def test_mixed_results_history_and_code_only_matching(self):
        """Match by code, record each outcome, and keep past results after later imports."""
        product = self.product()
        suffix = self.product('A-1-A2')
        run = self.run_import([(' a 1 ', 'Different name', 200), ('unknown', 'Synthetic A-1', 10), ('', 'Missing', 20), ('A1A', 'Suffix mismatch', 10)])
        self.assertEqual(run.status, 'completed')
        self.assertEqual(run.counts, {'updated': 1, 'review': 1, 'skipped': 2})
        self.assertEqual(run.filename, 'prices.xlsx')
        self.assertEqual(run.worksheet, 'Sheet')
        self.assertEqual(run.staff_name, 'import-staff')
        self.assertIsNotNone(run.finished_at)
        product.refresh_from_db()
        suffix.refresh_from_db()
        self.assertEqual(product.price, Decimal('200'))
        self.assertEqual(suffix.price, Decimal('100'))
        result = run.results.get(outcome='updated')
        self.assertEqual(result.old_price, Decimal('100'))
        self.assertEqual(result.new_price, Decimal('200'))
        self.assertEqual(result.product_code, 'A-1')
        self.assertEqual(result.source_rows[0]['name'], 'Different name')
        self.run_import([('A1', 'A', 250)])
        result.refresh_from_db()
        self.assertEqual(result.new_price, Decimal('200'))

    def test_product_normalized_uniqueness(self):
        """Reject equivalent product codes during validation and database writes."""
        self.product()
        with self.assertRaises(ValidationError):
            Product(code='a 1', name='Duplicate', price=1).full_clean()
        with transaction.atomic(), self.assertRaises(IntegrityError):
            self.product('a 1')
        with self.assertRaises(ValidationError):
            self.product(' - ')

    def test_leading_zeros_and_suffixes_are_distinct(self):
        """Keep leading zeros and suffixes significant when matching products."""
        leading = self.product('00123')
        numeric = self.product('123')
        suffix = self.product('A1A2')
        self.run_import([('00123', 'A', 250), ('A1A', 'A', 200)])
        for product, price in [(leading, '250'), (numeric, '100'), (suffix, '100')]:
            product.refresh_from_db()
            self.assertEqual(product.price, Decimal(price))

    def test_equal_duplicates_update_once_and_keep_all_sources(self):
        """Combine matching duplicate rows into one update while keeping both source rows."""
        product = self.product()
        run = self.run_import([('A-1', 'A', '200.00'), ('a 1', 'Other name', '200.0000')])
        self.assertEqual(run.counts, {'updated': 1})
        result = run.results.get()
        self.assertEqual([r['row'] for r in result.source_rows], [2, 3])
        self.assertEqual(result.source_rows[1]['code'], 'a 1')
        product.refresh_from_db()
        self.assertEqual(product.price, Decimal('200'))

    def test_conflicting_zero_or_invalid_duplicates_block_whole_group(self):
        """Leave a product unchanged if any duplicate row is conflicting, zero, or invalid."""
        product = self.product()
        for prices in [(200, 300), (200, -1), (200, 0), (0, 0), (200, '=1+1'), (200, '200.001')]:
            with self.subTest(prices=prices):
                run = self.run_import([('A1', 'A', price) for price in prices])
                self.assertEqual(run.results.get().outcome, 'review')
                product.refresh_from_db()
                self.assertEqual(product.price, Decimal('100'))

    def test_unchanged_preserves_timestamp_and_issues_no_product_write(self):
        """Avoid database updates and timestamp changes when the price already matches."""
        product = self.product()
        before = product.updated_at
        with CaptureQueriesContext(connection) as queries:
            run = self.run_import([('A1', 'A', 100)])
        product.refresh_from_db()
        self.assertEqual(product.updated_at, before)
        self.assertEqual(run.results.get().outcome, 'unchanged')
        self.assertFalse(any(q['sql'].startswith('UPDATE "excel_product_updater_product"') for q in queries))

    def test_zero_invalid_and_unrelated_valid_groups(self):
        """Skip or flag bad prices while still applying valid prices for other products."""
        product = self.product()
        other = self.product('B1')
        for value, outcome in [(0, 'skipped'), ('1.001', 'review'), (None, 'review'), ('NaN', 'review'), ('15.001', 'review')]:
            run = self.run_import([('A1', 'A', value), ('B1', 'B', 200)])
            self.assertEqual(run.results.get(normalized_code='A1').outcome, outcome)
        product.refresh_from_db()
        other.refresh_from_db()
        self.assertEqual(product.price, Decimal('100'))
        self.assertEqual(other.price, Decimal('200'))

    def test_missing_codes_are_separate_groups(self):
        """Report each row without a product code separately."""
        run = self.run_import([('', 'A', 10), (None, 'B', 20)])
        self.assertEqual(run.counts, {'review': 2})

    def test_same_submission_never_applies_twice_even_after_manual_edit(self):
        """Return the saved import on a retry without overwriting a later manual edit."""
        product = self.product()
        request_id = uuid4()
        run = self.run_import([('A1', 'A', 200)], request_id)
        Product.objects.filter(pk=product.pk).update(price=150)
        repeat = self.run_import([('A1', 'A', 300)], request_id)
        self.assertEqual(repeat.pk, run.pk)
        self.assertEqual(PriceImport.objects.count(), 1)
        product.refresh_from_db()
        self.assertEqual(product.price, Decimal('150'))

    def test_bad_workbook_persists_safe_failure_and_repeated_id_stays_failed(self):
        """Save a readable failure and keep that result when the same request is retried."""
        request_id = uuid4()
        run = service.import_prices(SimpleUploadedFile('bad.xlsx', b'bad'), self.user, request_id)
        self.assertEqual(run.status, 'failed')
        self.assertTrue(run.error)
        self.assertFalse(run.results.exists())
        self.assertEqual(self.run_import([('A', 'A', 10)], request_id).status, 'failed')

    def test_result_failure_rolls_back_all_product_changes(self):
        """Undo every price change if saving the import results fails."""
        first, second = self.product(), self.product('B1')
        # Fail after price updates to check that the transaction undoes them too.
        with patch.object(PriceImportResult.objects, 'bulk_create', side_effect=RuntimeError('private details')):
            with self.assertLogs(service.logger, level='ERROR'):
                run = self.run_import([('A1', 'A', 200), ('B1', 'B', 300)])
        first.refresh_from_db()
        second.refresh_from_db()
        self.assertEqual(first.price, Decimal('100'))
        self.assertEqual(second.price, Decimal('100'))
        self.assertEqual(run.status, 'failed')
        self.assertNotIn('private details', run.error)
        self.assertFalse(run.results.exists())

    def test_concurrent_manual_edit_during_parse_is_preserved(self):
        """Keep a manual price change made while the workbook is being read."""
        product = self.product()
        reader = service.read_workbook
        def edit_then_read(upload):
            Product.objects.filter(pk=product.pk).update(price=150)
            return reader(upload)
        with patch.object(service, 'read_workbook', side_effect=edit_then_read):
            run = self.run_import([('A1', 'A', 200)])
        product.refresh_from_db()
        self.assertEqual(product.price, Decimal('150'))
        self.assertEqual(run.results.get().outcome, 'review')

    def test_rename_delete_and_legacy_ambiguous_match_after_snapshot(self):
        """Require review if a product is renamed, deleted, or made ambiguous during import."""
        for operation in ['rename', 'delete', 'duplicate']:
            with self.subTest(operation=operation):
                Product.objects.all().delete()
                product = self.product()
                classifier = service.classify_rows
                def mutate(rows, products):
                    if operation == 'rename':
                        Product.objects.filter(pk=product.pk).update(code='B1')
                    elif operation == 'delete':
                        product.delete()
                    else:
                        # Simulate legacy/raw data bypassing the supported save path.
                        Product.objects.bulk_create([Product(code='a 1', normalized_code='legacy-key', name='Legacy duplicate', price=100)])
                    return classifier(rows, products)
                with patch.object(service, 'classify_rows', side_effect=mutate):
                    run = self.run_import([('A1', 'A', 200)])
                self.assertEqual(run.results.get().outcome, 'review')
                self.assertEqual(Product.objects.filter(price=200).count(), 0)

    def test_legacy_ambiguity_present_before_import(self):
        """Require review for duplicate matches left by older or direct database writes."""
        self.product()
        Product.objects.bulk_create([Product(code='a 1', normalized_code='legacy-key', name='Legacy', price=100)])
        run = self.run_import([('A1', 'A', 200)])
        self.assertEqual(run.results.get().outcome, 'review')

    def test_history_survives_user_and_product_deletion(self):
        """Keep the recorded staff and product details after their original records are deleted."""
        product = self.product()
        run = self.run_import([('A1', 'A', 200)])
        product.delete()
        self.user.delete()
        run.refresh_from_db()
        result = run.results.get()
        self.assertIsNone(run.created_by_id)
        self.assertEqual(run.staff_name, 'import-staff')
        self.assertIsNone(result.product_id)
        self.assertEqual(result.product_code, 'A-1')
        self.assertEqual(result.product_name, 'Synthetic A-1')

    def test_recover_interrupted_pending_and_preserve_completed_and_recent(self):
        """Fail stalled imports while preserving recent work and completed results."""
        old = PriceImport.objects.create(staff_name='staff', filename='old.xlsx')
        recent = PriceImport.objects.create(staff_name='staff', filename='recent.xlsx')
        complete = self.run_import([('unknown', 'A', 10)])
        PriceImport.objects.filter(pk=complete.pk).update(created_at=timezone.now() - timedelta(hours=2))
        PriceImport.objects.filter(pk=old.pk).update(created_at=timezone.now() - timedelta(hours=2))
        output = StringIO()
        call_command('recover_price_imports', stdout=output)
        old.refresh_from_db()
        recent.refresh_from_db()
        complete.refresh_from_db()
        self.assertEqual(old.status, 'failed')
        self.assertIn('Recovered 1', output.getvalue())
        self.assertEqual(recent.status, 'pending')
        self.assertEqual(complete.status, 'completed')
        repeat = self.run_import([('unknown', 'A', 10)], old.pk)
        self.assertEqual(repeat.status, 'failed')

    def test_recovery_fences_original_worker_before_application(self):
        """Prevent an import from applying prices after recovery has marked it as failed."""
        product = self.product()
        classifier = service.classify_rows
        def recover_then_classify(rows, products):
            PriceImport.objects.filter(status='pending').update(created_at=timezone.now() - timedelta(hours=2))
            service.recover_interrupted_imports()
            return classifier(rows, products)
        with patch.object(service, 'classify_rows', side_effect=recover_then_classify):
            run = self.run_import([('A1', 'A', 200)])
        self.assertEqual(run.status, 'failed')
        self.assertFalse(run.results.exists())
        product.refresh_from_db()
        self.assertEqual(product.price, Decimal('100'))

    def test_checked_in_synthetic_workbook(self):
        """Check that the example workbook produces the documented mix of outcomes."""
        from pathlib import Path
        call_command('seed_demo', stdout=StringIO())
        path = Path(__file__).resolve().parent.parent / 'examples' / 'demo_prices.xlsx'
        run = service.import_prices(
            SimpleUploadedFile(path.name, path.read_bytes()), self.user, uuid4(),
        )
        self.assertEqual(run.status, 'completed', run.error)
        self.assertEqual(run.counts, {'updated': 2, 'unchanged': 1, 'review': 2, 'skipped': 2})
        self.assertEqual(sum(len(result.source_rows) for result in run.results.all()), 8)

    def test_pending_repeated_submission_returns_without_processing(self):
        """Return an existing pending import without reading or applying another workbook."""
        product = self.product()
        pending = PriceImport.objects.create(staff_name=self.user.username, filename='pending.xlsx')
        with patch.object(service, 'read_workbook', side_effect=AssertionError('Must not parse')):
            run = self.run_import([('A1', 'A', 200)], pending.pk)
        self.assertEqual(run.status, 'pending')
        self.assertFalse(run.results.exists())
        product.refresh_from_db()
        self.assertEqual(product.price, Decimal('100'))

    def test_failed_conditional_product_update_requires_review(self):
        """Require review when the final database update finds that the product no longer matches."""
        product = self.product()
        with patch.object(Product.objects, 'filter') as filtered:
            filtered.return_value.update.return_value = 0
            run = self.run_import([('A1', 'A', 200)])
        self.assertEqual(run.results.get().outcome, 'review')
        product.refresh_from_db()
        self.assertEqual(product.price, Decimal('100'))

    def test_seed_is_idempotent_and_preserves_changed_prices(self):
        """Allow repeated demo setup without creating duplicates or resetting edited prices."""
        call_command('seed_demo', stdout=StringIO())
        Product.objects.filter(code='00123').update(price=25)
        call_command('seed_demo', stdout=StringIO())
        self.assertEqual(Product.objects.count(), 4)
        self.assertEqual(Product.objects.get(code='00123').price, Decimal('25'))
