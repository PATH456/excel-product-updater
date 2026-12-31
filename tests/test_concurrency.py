"""Use a second database connection to exercise a real concurrent manual edit."""
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal
from unittest.mock import patch
from uuid import uuid4

from django.contrib.auth import get_user_model
from django.db import connections
from django.test import TransactionTestCase

from excel_product_updater.models import Product
from excel_product_updater.services import excel_prices as service
from .helpers import make_workbook


class ConcurrentEditTests(TransactionTestCase):
    def test_manual_edit_from_another_connection_during_parsing_is_preserved(self):
        """Use a separate database connection to confirm that a concurrent manual edit is kept."""
        user = get_user_model().objects.create_user(username='concurrent-staff', is_staff=True)
        product = Product.objects.create(code='A1', name='Synthetic product', price=100)
        reader = service.read_workbook

        def manual_edit():
            """Save from another thread, which gives Django a separate connection."""
            try:
                current = Product.objects.get(pk=product.pk)
                current.price = Decimal('150')
                current.save()
            finally:
                # Close the worker thread's connection even if its update fails.
                connections.close_all()

        def read_after_edit(upload):
            # Finish the manual edit after the import snapshot, before reading rows.
            with ThreadPoolExecutor(max_workers=1) as executor:
                executor.submit(manual_edit).result(timeout=10)
            return reader(upload)

        with patch.object(service, 'read_workbook', side_effect=read_after_edit):
            run = service.import_prices(make_workbook([('A1', 'A', 200)]), user, uuid4())
        product.refresh_from_db()
        self.assertEqual(run.status, 'completed', run.error)
        self.assertEqual(product.price, Decimal('150'))
        self.assertEqual(run.results.get().outcome, 'review')
