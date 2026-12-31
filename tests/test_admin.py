from datetime import timedelta
from unittest.mock import patch
from uuid import uuid4

from django.contrib.auth import get_user_model
from django.contrib.auth.models import Permission
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import Client, TestCase
from django.urls import reverse
from django.utils import timezone

from excel_product_updater.forms import ExcelUploadForm
from excel_product_updater.models import PriceImport, Product
from excel_product_updater.services.excel_prices import import_prices
from .helpers import make_workbook


class AdminTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        """Create shared starting data; Django isolates database changes between tests."""
        cls.staff = get_user_model().objects.create_user(username='staff', password='test-only-password', is_staff=True)
        cls.staff.user_permissions.add(Permission.objects.get(codename='change_product'))
        cls.product = Product.objects.create(code='A1', name='Synthetic product', price=100)

    def setUp(self):
        """Start each test with an authorized staff session and the import URLs."""
        self.client.force_login(self.staff)
        self.upload_url = reverse('admin:price_upload')
        self.history_url = reverse('admin:price_history')

    def token(self, user=None):
        """Create the same signed upload token that the real form would issue."""
        return ExcelUploadForm(user=user or self.staff).initial['submission_token']

    def submit(self, token=None, upload=None):
        """Submit a valid sample upload unless the test supplies another file or token."""
        return self.client.post(self.upload_url, {
            'submission_token': token or self.token(),
            'file': upload or make_workbook([('A1', 'A', 200)]),
        })

    def test_upload_applies_and_redirects_to_persistent_results(self):
        """Apply an upload and show its saved results and history entry."""
        response = self.submit()
        run = PriceImport.objects.get()
        self.assertRedirects(response, reverse('admin:price_results', args=[run.pk]))
        response = self.client.get(response.url)
        self.assertContains(response, 'Updated')
        self.assertContains(response, 'Previous price')
        self.assertContains(response, 'Applied price')
        self.assertContains(response, 'Synthetic product')
        self.assertNotContains(response, 'Original spreadsheet values')
        self.assertNotContains(response, 'Proposed / applied price')
        self.assertEqual(run.results.get().source_rows[0]['row'], 2)
        self.assertContains(response, 'historical snapshots')
        self.product.refresh_from_db()
        self.assertEqual(self.product.price, 200)
        self.assertContains(self.client.get(self.history_url), 'prices.xlsx')

    def test_navigation_and_english_form(self):
        """Show the upload and history links, expected form text, and CSRF field."""
        response = self.client.get(reverse('admin:excel_product_updater_product_changelist'))
        self.assertContains(response, 'Upload prices from Excel')
        self.assertContains(response, 'Price import history')
        response = self.client.get(self.upload_url)
        self.assertContains(response, 'Product Code')
        self.assertContains(response, 'csrfmiddlewaretoken')
        self.assertContains(response, 'Upload and apply prices')

    def test_workflows_are_registered_beside_products(self):
        """Show working upload and history entries beside Products in the Admin menu."""
        for url in [reverse('admin:index'), reverse('admin:app_list', args=['excel_product_updater'])]:
            response = self.client.get(url)
            app = next(app for app in response.context['app_list']
                       if app['app_label'] == 'excel_product_updater')
            entries = {model['object_name']: model for model in app['models']}
            self.assertEqual(set(entries), {'Product', 'UploadPrices', 'PriceImportHistory'})
            for model_name in ['UploadPrices', 'PriceImportHistory']:
                self.assertFalse(entries[model_name].get('add_url'))
                self.assertEqual(self.client.get(entries[model_name]['admin_url']).status_code, 200)
        self.assertEqual(
            self.client.get(reverse('admin:excel_product_updater_uploadprices_changelist')).context['opts'].model_name,
            'uploadprices',
        )

    def test_registered_upload_accepts_workbook(self):
        """Check that an Excel upload through the Admin menu updates the product's price."""
        self.upload_url = reverse('admin:excel_product_updater_uploadprices_changelist')
        response = self.submit()
        self.assertEqual(response.status_code, 302)
        self.assertEqual(PriceImport.objects.get().status, 'completed')
        self.product.refresh_from_db()
        self.assertEqual(self.product.price, 200)


    def test_view_only_staff_cannot_use_workflow_menu_entries(self):
        """Hide upload and history shortcuts from viewers and block their direct URLs."""
        viewer = get_user_model().objects.create_user(username='menu-viewer', is_staff=True)
        viewer.user_permissions.add(Permission.objects.get(codename='view_product'))
        self.client.force_login(viewer)
        response = self.client.get(reverse('admin:index'))
        self.assertNotContains(response, 'Upload prices from Excel')
        self.assertNotContains(response, 'Price import history')
        for name in ['uploadprices', 'priceimporthistory']:
            with self.subTest(workflow=name):
                url = reverse(f'admin:excel_product_updater_{name}_changelist')
                self.assertEqual(self.client.get(url).status_code, 403)
                self.assertEqual(self.client.post(url).status_code, 403 if name == 'uploadprices' else 405)
        self.assertFalse(PriceImport.objects.exists())

    def test_workflow_registrations_have_no_record_editing_routes(self):
        """Keep workflow entries from exposing add, edit, or delete pages."""
        for name in ['uploadprices', 'priceimporthistory']:
            url = reverse(f'admin:excel_product_updater_{name}_changelist')
            for suffix in ['add/', '1/change/', '1/delete/']:
                self.assertEqual(self.client.get(url + suffix).status_code, 404)

    def test_authentication_and_authorization_on_all_routes(self):
        """Require a staff login and product-change permission to use the import pages."""
        run = import_prices(make_workbook([('unknown', 'A', 10)]), self.staff, uuid4())
        urls = [self.upload_url, self.history_url, reverse('admin:price_results', args=[run.pk])]
        self.client.logout()
        for url in urls:
            self.assertEqual(self.client.get(url).status_code, 302)
        ordinary = get_user_model().objects.create_user(username='ordinary', is_staff=False)
        self.client.force_login(ordinary)
        self.assertEqual(self.client.get(self.upload_url).status_code, 302)
        staff_without_permission = get_user_model().objects.create_user(username='viewer', is_staff=True)
        staff_without_permission.user_permissions.add(Permission.objects.get(codename='view_product'))
        self.client.force_login(staff_without_permission)
        for url in urls:
            self.assertEqual(self.client.get(url).status_code, 403)
        self.assertEqual(self.submit().status_code, 403)

    def test_csrf_is_required_and_valid_token_allows_upload(self):
        """Reject uploads without CSRF protection and accept one with a valid CSRF token."""
        # Django normally skips CSRF checks in tests; enable them for this case.
        client = Client(enforce_csrf_checks=True)
        client.force_login(self.staff)
        self.assertEqual(client.post(self.upload_url, {'submission_token': self.token(), 'file': make_workbook([('A1', 'A', 200)])}).status_code, 403)
        client.get(self.upload_url)
        csrf = client.cookies['csrftoken'].value
        response = client.post(self.upload_url, {'csrfmiddlewaretoken': csrf, 'submission_token': self.token(), 'file': make_workbook([('A1', 'A', 200)])})
        self.assertEqual(response.status_code, 302)

    def test_replayed_token_returns_same_import(self):
        """Reuse the saved result when a browser submits the same upload token twice."""
        token = self.token()
        first = self.submit(token)
        second = self.submit(token, make_workbook([('A1', 'A', 300)]))
        self.assertEqual(first.url, second.url)
        self.assertEqual(PriceImport.objects.count(), 1)
        self.product.refresh_from_db()
        self.assertEqual(self.product.price, 200)

    def test_invalid_expired_and_other_user_submission_tokens(self):
        """Reject upload tokens that are invalid, expired, or issued to another user."""
        other = get_user_model().objects.create_user(username='other')
        tokens = ['bad-token', self.token(other)]
        for token in tokens:
            self.assertContains(self.submit(token), 'Upload session expired or is invalid')
        with patch('django.core.signing.time.time', return_value=0):
            expired = self.token()
        self.assertContains(self.submit(expired), 'Upload session expired or is invalid')
        self.assertEqual(PriceImport.objects.count(), 0)

    def test_missing_empty_unsupported_oversized_and_corrupt_files(self):
        """Show useful errors for missing, empty, unsupported, oversized, or corrupt uploads."""
        response = self.client.post(self.upload_url, {'submission_token': self.token()})
        self.assertContains(response, 'This field is required')
        cases = [(SimpleUploadedFile('empty.xlsx', b''), 'empty'),
                 (SimpleUploadedFile('prices.csv', b'code,name,price'), 'Only .xlsx'),
                 (SimpleUploadedFile('big.xlsx', b'x' * (5 * 1024 * 1024 + 1)), '5 MiB')]
        for upload, message in cases:
            self.assertContains(self.submit(upload=upload), message)
        self.assertFalse(PriceImport.objects.exists())
        response = self.submit(upload=SimpleUploadedFile('bad.xlsx', b'bad'))
        self.assertEqual(response.status_code, 302)
        self.assertContains(self.client.get(response.url), 'Cannot read this workbook')

    def test_every_outcome_is_visible_and_all_results_are_paginated(self):
        """Display every outcome and split long result lists across pages."""
        rows = [('A1', 'A', 200), ('', 'Missing code', 20)] + [(f'UNKNOWN{i}', f'Synthetic {i}', 20) for i in range(55)]
        run = import_prices(make_workbook(rows), self.staff, uuid4())
        url = reverse('admin:price_results', args=[run.pk])
        first = self.client.get(url)
        second = self.client.get(url, {'page': 2})
        self.assertEqual(len(first.context['page']), 50)
        self.assertEqual(len(second.context['page']), 7)
        self.assertContains(first, 'Updated')
        self.assertContains(first, 'Needs review')
        self.assertContains(first, 'Skipped')
        self.assertContains(first, '<span class="not-applied">Not applied</span>', count=49, html=True)
        self.assertContains(second, 'UNKNOWN54')
        unchanged = import_prices(make_workbook([('A1', 'A', 200)]), self.staff, uuid4())
        self.assertContains(self.client.get(reverse('admin:price_results', args=[unchanged.pk])), 'Unchanged')


    def test_history_pagination_and_automatic_recovery(self):
        """Show 30 imports per page and mark stalled imports as failed on a history visit."""
        PriceImport.objects.bulk_create([
            PriceImport(staff_name='staff', filename=f'{index}.xlsx') for index in range(31)
        ])
        old = PriceImport.objects.first()
        PriceImport.objects.filter(pk=old.pk).update(created_at=timezone.now() - timedelta(hours=2))
        # Use the menu route to verify recovery through the page staff actually open.
        url = reverse('admin:excel_product_updater_priceimporthistory_changelist')
        first = self.client.get(url)
        second = self.client.get(url, {'page': 2})
        self.assertEqual(len(first.context['page']), 30)
        self.assertEqual(len(second.context['page']), 1)
        self.assertEqual(first.context['page'].paginator.count, 31)
        old.refresh_from_db()
        self.assertEqual(old.status, 'failed')
        self.assertEqual(PriceImport.objects.filter(status='pending').count(), 30)

    def test_spreadsheet_and_filename_html_are_escaped(self):
        """Display uploaded HTML as text so it cannot become active page content."""
        run = import_prices(make_workbook([('<script>alert(1)</script>', '<b>name</b>', 10)], filename='<img onerror=alert(1)>.xlsx'), self.staff, uuid4())
        response = self.client.get(reverse('admin:price_results', args=[run.pk]))
        self.assertContains(response, '&lt;script&gt;')
        self.assertContains(response, '&lt;img')
        self.assertNotContains(response, '<script>alert(1)</script>')
        self.assertNotContains(response, '<b>name</b>')

    def test_method_restrictions_and_unknown_import(self):
        """Reject unsupported HTTP methods and return 404 for an unknown import."""
        self.assertEqual(self.client.put(self.upload_url).status_code, 405)
        self.assertEqual(self.client.post(self.history_url).status_code, 405)
        self.assertEqual(self.client.get(reverse('admin:price_results', args=[uuid4()])).status_code, 404)

    def test_admin_product_form_rejects_normalized_duplicate(self):
        """Show a form error when a new product code is equivalent to an existing code."""
        self.staff.user_permissions.add(Permission.objects.get(codename='add_product'))
        response = self.client.post(reverse('admin:excel_product_updater_product_add'), {'code': ' a-1 ', 'name': 'Duplicate', 'price': '10'})
        self.assertContains(response, 'A product with this normalized code already exists')
        self.assertEqual(Product.objects.count(), 1)
