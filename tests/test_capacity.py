"""Exercise the documented workbook dimensions using an isolated test database."""
from decimal import Decimal
from io import BytesIO
from time import perf_counter
from uuid import uuid4
from zipfile import ZipFile

from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from openpyxl import Workbook

from excel_product_updater.models import Product
from excel_product_updater.services.excel_prices import import_prices, MAX_FILE_BYTES, MAX_UNCOMPRESSED_BYTES


class CapacityTests(TestCase):
    def test_ten_thousand_updates_with_one_hundred_populated_columns(self):
        """Import 10,000 rows with 100 populated columns and verify every price and result."""
        user = get_user_model().objects.create_user(username='capacity-staff', is_staff=True)
        Product.objects.bulk_create([
            Product(code=f'CAP{i:05}', normalized_code=f'CAP{i:05}', name=f'Synthetic {i}', price=10)
            for i in range(10000)
        ], batch_size=200)
        # Stream workbook creation to avoid holding a million cells in memory.
        book = Workbook(write_only=True)
        sheet = book.create_sheet('Synthetic capacity test')
        sheet.append(['Product Code', 'Product Name', 'Price'] + [f'Extra {i}' for i in range(97)])
        for index in range(10000):
            sheet.append([f'CAP{index:05}', f'Synthetic {index}', 25.5] + [1] * 97)
        stream = BytesIO()
        book.save(stream)
        book.close()
        compressed_size = stream.tell()
        self.assertLess(compressed_size, MAX_FILE_BYTES)
        with ZipFile(stream) as archive:
            decompressed_size = sum(item.file_size for item in archive.infolist())
        self.assertLess(decompressed_size, MAX_UNCOMPRESSED_BYTES)
        # Report timing for reference; pass/fail depends on correctness, not machine speed.
        started = perf_counter()
        run = import_prices(SimpleUploadedFile('capacity.xlsx', stream.getvalue()), user, uuid4())
        elapsed = perf_counter() - started
        self.assertEqual(run.status, 'completed', run.error)
        self.assertEqual(run.counts, {'updated': 10000})
        self.assertEqual(run.results.count(), 10000)
        self.assertEqual(Product.objects.filter(price=Decimal('25.50')).count(), 10000)
        print(f'\nCapacity: 10000 rows × 100 columns, {compressed_size} compressed bytes, '
              f'{decompressed_size} decompressed bytes; import {elapsed:.2f}s.')
