"""Render README screenshots from real Admin views using an isolated database.

Requires a local Google Chrome or Chromium installation. No development data or
credentials are read, and screenshot imports never change the local database.
"""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from uuid import uuid4
from io import BytesIO

ROOT = Path(__file__).resolve().parent.parent


def main():
    chrome = next((path for name in ('google-chrome', 'chromium', 'chromium-browser')
                   if (path := shutil.which(name))), None)
    if chrome is None:
        raise SystemExit('Install Google Chrome or Chromium to generate screenshots.')

    sys.path.insert(0, str(ROOT))
    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'demo.settings')
    import django
    from django.conf import settings
    settings.DATABASES = {'default': {'ENGINE': 'django.db.backends.sqlite3', 'NAME': ':memory:'}}
    django.setup()

    from django.contrib.auth import get_user_model
    from django.contrib.auth.models import Permission
    from django.core.files.uploadedfile import SimpleUploadedFile
    from django.core.management import call_command
    from django.test import Client
    from django.urls import reverse
    from openpyxl import Workbook
    from excel_product_updater.services.excel_prices import import_prices

    call_command('migrate', verbosity=0)
    call_command('seed_demo', verbosity=0)
    staff = get_user_model().objects.create_user(username='demo-staff', is_staff=True)
    staff.user_permissions.add(Permission.objects.get(codename='change_product'))
    catalog = {p['code']: p for p in json.loads(
        (ROOT / 'excel_product_updater' / 'demo_products.json').read_text(encoding='utf-8')
    )}
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Demo prices'
    sheet.append(['Product Code', 'Product Name', 'Price'])
    for code, price in [
        ('AQA-RV24QE', 18990000), ('RS64R53012C/SV', 26490000),
        ('RX12VHP5WB', 18490000), ('HBA514BS3', 11490000),
        ('TK-AS500-ZVN', 0), ('55Y76', '12990000.001'), ('HP8108/00', 299000),
    ]:
        sheet.append([code, catalog[code]['name'], price])
    stream = BytesIO()
    workbook.save(stream)
    workbook.close()
    run = import_prices(
        SimpleUploadedFile('demo_electronics_prices.xlsx', stream.getvalue()), staff, uuid4(),
    )
    if run.status != 'completed':
        raise RuntimeError(run.error)
    client = Client()
    client.force_login(staff)
    admin_static = Path(django.__file__).parent / 'contrib' / 'admin' / 'static'
    output = ROOT / 'docs' / 'images'
    output.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix='price-updater-screenshots-') as directory:
        temp = Path(directory)
        for name, url in [
            ('upload', reverse('admin:price_upload')),
            ('results', reverse('admin:price_results', args=[run.pk])),
        ]:
            response = client.get(url)
            if response.status_code != 200:
                raise RuntimeError(f'{url}: HTTP {response.status_code}')
            html = response.content.decode().replace('/static/admin/', admin_static.as_uri() + '/admin/')
            # Use the Admin's supported light theme so captures are consistent.
            html = html.replace('<head>', '<head><script>localStorage.setItem("theme", "light");</script>')
            source = temp / f'{name}.html'
            source.write_text(html, encoding='utf-8')
            result = subprocess.run([
                chrome, '--headless=new', '--no-sandbox', '--disable-gpu',
                '--disable-dev-shm-usage', '--hide-scrollbars',
                '--allow-file-access-from-files', '--no-first-run', '--no-default-browser-check',
                f'--user-data-dir={temp / "chrome-profile"}', '--window-size=1680,1050',
                '--force-device-scale-factor=1', '--virtual-time-budget=2000',
                f'--screenshot={output / (name + ".png")}', source.as_uri(),
            ], capture_output=True, text=True, timeout=45)
            if result.returncode:
                raise RuntimeError(result.stderr)
            print(output / f'{name}.png')


if __name__ == '__main__':
    main()
