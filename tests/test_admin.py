from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.db import connection
from django.test import Client, TestCase, override_settings
from django.urls import reverse

from excel_product_updater.models import PriceUpdate


class AdminEntryTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        cls.staff = get_user_model().objects.create_user("staff", is_staff=True)
        cls.superuser = get_user_model().objects.create_superuser(
            "admin", "admin@example.com", "test-only-password"
        )

    def setUp(self):
        self.url = reverse("admin:excel_product_updater_priceupdate_changelist")

    def test_anonymous_is_redirected_to_login(self):
        response = self.client.get(self.url)
        self.assertRedirects(response, reverse("admin:login") + "?next=" + self.url)

    @override_settings(LANGUAGE_CODE="en")
    def test_admin_users_see_vietnamese_page_and_navigation(self):
        for user in (self.staff, self.superuser):
            with self.subTest(user=user.username):
                self.client.force_login(user)
                self.assertContains(self.client.get(reverse("admin:index")), self.url)
                response = self.client.get(self.url)
                self.assertContains(response, "Cập nhật giá từ file Excel")
                self.assertContains(response, "Tải lên tệp Excel")
                self.assertContains(response, 'lang="vi"')
                self.assertContains(response, 'type="file"')
                self.assertContains(response, 'accept=".xlsx"')
                self.assertContains(response, 'enctype="multipart/form-data"')

    def test_page_has_no_model_table(self):
        self.client.force_login(self.staff)
        self.assertNotIn(PriceUpdate._meta.db_table, connection.introspection.table_names())

    def test_upload_accepts_xlsx_extension_and_shows_filename(self):
        # Content parsing is the next milestone; this form checks the extension only.
        self.client.force_login(self.staff)
        for name in ("products.xlsx", "products.XLSX"):
            with self.subTest(name=name):
                response = self.client.post(self.url, {
                    "excel_file": SimpleUploadedFile(name, b"sample upload content"),
                })
                self.assertContains(response, "Đã nhận tệp:")
                self.assertContains(response, name)
                self.assertFalse(response.context["form"].errors)

    @override_settings(LANGUAGE_CODE="en")
    def test_upload_errors_are_vietnamese(self):
        self.client.force_login(self.staff)
        cases = [
            ({}, "Vui lòng chọn tệp Excel để tải lên."),
            ({"excel_file": SimpleUploadedFile("empty.xlsx", b"")},
             "Tệp đã chọn không có nội dung."),
        ]
        for name in ("products.xls", "products.csv", "products.xlsm", "products.xlxs"):
            cases.append((
                {"excel_file": SimpleUploadedFile(name, b"sample upload content")},
                "Chỉ chấp nhận tệp Excel có đuôi .xlsx.",
            ))
        for data, message in cases:
            with self.subTest(message=message, data=data):
                response = self.client.post(self.url, data)
                self.assertContains(response, message)
                self.assertNotContains(response, "Đã nhận tệp:")

    def test_upload_requires_csrf_token(self):
        client = Client(enforce_csrf_checks=True)
        client.force_login(self.staff)
        self.assertEqual(client.post(self.url).status_code, 403)
        response = client.get(self.url)
        self.assertContains(response, 'name="csrfmiddlewaretoken"')
        response = client.post(self.url, {
            "csrfmiddlewaretoken": client.cookies["csrftoken"].value,
            "excel_file": SimpleUploadedFile("products.xlsx", b"sample upload content"),
        })
        self.assertContains(response, "Đã nhận tệp:")

    def test_entry_has_no_add_link_or_record_routes(self):
        self.client.force_login(self.superuser)
        response = self.client.get(reverse("admin:index"))
        self.assertNotContains(response, self.url + "add/")
        for suffix in ("add/", "1/change/", "1/delete/", "1/history/"):
            with self.subTest(suffix=suffix):
                self.assertEqual(self.client.get(self.url + suffix).status_code, 404)
