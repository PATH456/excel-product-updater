"""Bounded workbook parsing, grouped validation, and atomic audited price changes.

Adapted in structure from the user's store importer, with independent English
validation, unchanged-write avoidance and recovery checks.
"""
from collections import Counter, defaultdict
from datetime import timedelta
from decimal import Decimal, InvalidOperation
import logging
import math
import re
from pathlib import Path
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring, iterparse
from django.db import transaction
from django.utils import timezone
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

from ..codes import normalize_code
from ..models import PriceImport, PriceImportResult, Product

logger = logging.getLogger(__name__)
MAX_FILE_BYTES = 5 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 50 * 1024 * 1024
MAX_ARCHIVE_ENTRIES = 2000
MAX_ROWS = 10000
MAX_COLUMNS = 100
HEADERS = ('Product Code', 'Product Name', 'Price')
PRODUCT_FIELDS = ('pk', 'name', 'code', 'price', 'updated_at')
STALE_AFTER = timedelta(hours=1)


class WorkbookError(ValueError):
    """A safe message that can be displayed to staff."""


def parse_price(value):
    """Accept plain decimal prices that represent exact cents, including trailing zeros."""
    if isinstance(value, bool) or not isinstance(value, (str, int, float, Decimal)):
        raise ValueError('Price must be a number.')
    text = str(value).strip()
    if not re.fullmatch(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)', text):
        raise ValueError('Use plain decimal numbers, such as 15000 or 15000.00, without thousands separators or formulas.')
    try:
        price = Decimal(text)
        if not price.is_finite() or price < 0 or price > Decimal('9999999999.99'):
            raise ValueError('Price must be between 0 and 9999999999.99.')
        if price != price.quantize(Decimal('0.01')):
            raise ValueError('Price supports at most two decimal places; no rounding is applied.')
    except InvalidOperation as exc:
        raise ValueError('Price must be a finite decimal number.') from exc
    return price


def validate_archive(upload):
    """Inspect actual worksheet coordinates, rather than trusting Excel dimensions."""
    upload.seek(0)
    with ZipFile(upload) as archive:
        entries = archive.infolist()
        if len(entries) > MAX_ARCHIVE_ENTRIES or sum(item.file_size for item in entries) > MAX_UNCOMPRESSED_BYTES:
            raise WorkbookError('Workbook exceeds the 50 MiB decompressed or 2000 archive-entry limit.')
        if any('vbaproject' in item.filename.lower() for item in entries):
            raise WorkbookError('Macro-enabled workbooks are not supported. Save as .xlsx.')
        content_types = fromstring(archive.read('[Content_Types].xml'))
        workbook_types = [item.attrib.get('ContentType') for item in content_types
                          if item.attrib.get('PartName') == '/xl/workbook.xml']
        if workbook_types != ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml']:
            raise WorkbookError('Only standard .xlsx workbooks are supported.')
        worksheet_parts = {item.attrib.get('PartName', '').lstrip('/') for item in content_types
                           if item.attrib.get('ContentType', '').endswith('worksheet+xml')}
        namespace = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        for entry in entries:
            # Inspect declared sheet parts even if their filenames are unusual.
            if entry.filename.endswith('.xml') or entry.filename in worksheet_parts:
                with archive.open(entry) as stream:
                    for _, element in iterparse(stream, events=('end',)):
                        if element.tag == namespace + 'row':
                            if int(element.attrib.get('r', 0)) > MAX_ROWS + 1:
                                raise WorkbookError('Worksheet exceeds the physical row limit (10000 data rows plus one header row).')
                        elif element.tag == namespace + 'c':
                            column, row = coordinate_from_string(element.attrib['r'])
                            if column_index_from_string(column) > MAX_COLUMNS:
                                raise WorkbookError('Worksheet exceeds the 100-column limit.')
                            if row > MAX_ROWS + 1:
                                raise WorkbookError('Worksheet exceeds the physical row limit.')
                        element.clear()
    upload.seek(0)


def read_workbook(upload):
    """Require headers on row 1 of the first sheet and keep source details for each row."""
    workbook = None
    try:
        if Path(upload.name).suffix.lower() != '.xlsx':
            raise WorkbookError('Only .xlsx files are supported.')
        upload.seek(0, 2)
        if upload.tell() > MAX_FILE_BYTES:
            raise WorkbookError('File exceeds the 5 MiB upload limit.')
        if upload.tell() == 0:
            raise WorkbookError('The file is empty.')
        validate_archive(upload)
        workbook = load_workbook(upload, read_only=True, data_only=False, keep_links=False)
        if not workbook.worksheets:
            raise WorkbookError('Workbook has no worksheets.')
        sheet = workbook.worksheets[0]
        # Read actual cells instead of trusting the workbook's reported used range.
        sheet.reset_dimensions()
        header = None
        rows = []
        for row_number, cells in enumerate(sheet.iter_rows(max_col=MAX_COLUMNS), 1):
            if header is None:
                values = [' '.join(str(cell.value or '').split()).casefold() for cell in cells]
                keys = [name.casefold() for name in HEADERS]
                if any(values.count(key) > 1 for key in keys):
                    raise WorkbookError('Required headers must not be duplicated.')
                if all(key in values for key in keys):
                    header = [values.index(key) for key in keys]
                    continue
                raise WorkbookError('The first row must contain Product Code, Product Name and Price headers.')
            if row_number > MAX_ROWS + 1:
                raise WorkbookError('Worksheet exceeds 10000 physical data rows, including blank rows.')
            if all(cell.value is None or str(cell.value).strip() == '' for cell in cells):
                continue
            selected = [cells[index] for index in header]
            code, name, raw_price = [cell.value for cell in selected]
            source = {'row': row_number, 'code': '' if code is None else str(code),
                      'name': '' if name is None else str(name),
                      'price': '' if raw_price is None else str(raw_price),
                      'types': [cell.data_type for cell in selected]}
            error = ''
            price = None
            if selected[0].data_type == 'f' or selected[2].data_type == 'f':
                error = 'Code and price formulas are not allowed. Copy the cells and use Paste Special → Values before uploading.'
            elif isinstance(code, bool) or not isinstance(code, (str, int, float, type(None))):
                error = 'Product code must be text or an integer. Use text to preserve leading zeros.'
            elif isinstance(code, float) and (not math.isfinite(code) or not code.is_integer()):
                error = 'Numeric product codes must be whole numbers. Store codes as text.'
            else:
                if isinstance(code, float):
                    code = str(int(code))
                try:
                    price = parse_price(raw_price)
                except ValueError as exc:
                    error = str(exc)
            rows.append({'source': source, 'code': normalize_code(code), 'price': price, 'error': error})
        if header is None:
            raise WorkbookError('The first row must contain Product Code, Product Name and Price headers.')
        if not rows:
            raise WorkbookError('Worksheet has no nonblank data rows.')
        return sheet.title, rows
    except WorkbookError:
        raise
    except Exception as exc:
        raise WorkbookError('Cannot read this workbook. Upload a valid, unencrypted .xlsx file.') from exc
    finally:
        if workbook is not None:
            workbook.close()


def group_products(products):
    """Keep all products for each matching key so duplicate matches remain visible."""
    matches = defaultdict(list)
    for product in products:
        code = normalize_code(product['code'])
        if code:
            matches[code].append(product)
    return matches


def classify_rows(rows, products):
    """Choose an outcome for each code group without writing any price changes."""
    groups = defaultdict(list)
    for row in rows:
        # Missing codes stay separate: two blank codes do not identify the same product.
        groups[row['code'] or ('missing', row['source']['row'])].append(row)
    results = []
    for group in groups.values():
        code = group[0]['code']
        result = PriceImportResult(
            normalized_code=code, source_rows=[row['source'] for row in group], outcome='review',
            product_code=group[0]['source']['code'], product_name=group[0]['source']['name'],
        )
        candidates = products.get(code, [])
        if len(candidates) == 1:
            product = candidates[0]
            result.product_id = product['pk']
            result.product_code = product['code']
            result.product_name = product['name']
            result.old_price = product['price']
        valid_prices = {row['price'] for row in group if row['price'] is not None}
        if len(valid_prices) == 1:
            result.new_price = next(iter(valid_prices))
        if not code:
            result.explanation = 'Missing Product Code.'
        elif any(row['error'] for row in group):
            result.explanation = ' '.join(dict.fromkeys(row['error'] for row in group if row['error']))
            if len(group) > 1:
                result.explanation += ' The entire duplicate group requires review because a row is invalid.'
        elif any(row['price'] == 0 for row in group):
            result.outcome = 'skipped' if len(group) == 1 else 'review'
            result.explanation = 'Zero price is skipped to avoid accidentally making a product free.' if len(group) == 1 else 'Duplicate group contains a zero price; review the entire group.'
        elif len(valid_prices) != 1:
            result.explanation = 'Duplicate product codes have conflicting prices; review the entire group.'
        elif not candidates:
            result.outcome = 'skipped'
            result.explanation = 'No product matches this normalized code.'
        elif len(candidates) > 1:
            result.explanation = 'Multiple products match this normalized code; no product was selected.'
        else:
            result.outcome = 'unchanged' if result.new_price == result.old_price else 'updated'
            result.explanation = 'Price already matches; no product write.' if result.outcome == 'unchanged' else 'Imported price applied.'
        results.append(result)
    return results


def recover_interrupted_imports():
    """Expire old pending runs. The apply transaction checks this state again."""
    return PriceImport.objects.filter(status='pending', created_at__lt=timezone.now() - STALE_AFTER).update(
        status='failed', finished_at=timezone.now(),
        error='Processing was interrupted or exceeded one hour. No partial price changes were committed. Open a new upload page to try again.',
    )


def import_prices(upload, user, request_id):
    """Process an upload once and save its price changes and results in one transaction."""
    recover_interrupted_imports()
    run, created = PriceImport.objects.get_or_create(pk=request_id, defaults={
        'created_by': user, 'staff_name': user.get_username(), 'filename': Path(upload.name).name[:255],
    })
    # Repeated submissions reuse the first run, including pending or failed runs.
    if not created:
        return run
    worksheet = ''
    try:
        # Observe products before parsing so edits made during parsing are detected too.
        snapshot = group_products(Product.objects.order_by('pk').values(*PRODUCT_FIELDS))
        worksheet, rows = read_workbook(upload)
        results = classify_rows(rows, snapshot)
        with transaction.atomic():
            # SQLite ignores select_for_update. A write BEFORE the current snapshot
            # serializes other writers. The status predicate also fences recovery.
            active = PriceImport.objects.filter(pk=run.pk, status='pending').update(worksheet=worksheet)
            if not active:
                run.refresh_from_db()
                return run
            current = group_products(Product.objects.select_for_update().order_by('pk').values(*PRODUCT_FIELDS))
            current_ids = {p['pk'] for group in current.values() for p in group}
            for result in results:
                if result.product_id and result.product_id not in current_ids:
                    result.product_id = None
                if result.outcome not in ('updated', 'unchanged'):
                    continue
                # Preserve manual edits made since the initial product snapshot.
                if current.get(result.normalized_code) != snapshot[result.normalized_code]:
                    result.outcome = 'review'
                    result.explanation = 'Product changed during processing. Review it and upload again; no price was applied.'
                    continue
                if result.outcome == 'unchanged':
                    continue
                product = snapshot[result.normalized_code][0]
                # Check the original values again as part of the price update itself.
                updated = Product.objects.filter(
                    pk=product['pk'], name=product['name'], code=product['code'],
                    price=product['price'], updated_at=product['updated_at'],
                ).update(price=result.new_price, updated_at=timezone.now())
                if not updated:
                    result.outcome = 'review'
                    result.explanation = 'Product changed during processing; no price was applied.'
            for result in results:
                result.run = run
            # Price changes and their history either commit together or roll back together.
            PriceImportResult.objects.bulk_create(results, batch_size=200)
            counts = dict(Counter(result.outcome for result in results))
            PriceImport.objects.filter(pk=run.pk).update(
                status='completed', counts=counts, finished_at=timezone.now(),
            )
    except Exception as exc:
        error = str(exc) if isinstance(exc, WorkbookError) else 'Import failed. All price changes for this import were rolled back. Open a new upload page to try again.'
        if not isinstance(exc, WorkbookError):
            logger.exception('Price import %s failed', run.pk)
        PriceImport.objects.filter(pk=run.pk, status='pending').update(
            status='failed', worksheet=worksheet, error=error, finished_at=timezone.now(),
        )
    run.refresh_from_db()
    return run
