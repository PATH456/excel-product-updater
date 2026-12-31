from decimal import Decimal
import json
from pathlib import Path

from django.core.management.base import BaseCommand

from ...codes import normalize_code
from ...models import Product

DEMO_PRODUCTS = json.loads(
    (Path(__file__).resolve().parents[2] / 'demo_products.json').read_text(encoding='utf-8')
)


class Command(BaseCommand):
    help = 'Create 100 English catalog products and refresh names, preserving existing prices.'

    def handle(self, *args, **options):
        created_count = 0
        renamed_count = 0
        for product in DEMO_PRODUCTS:
            code, name, price = product['code'], product['name'], product['price']
            instance, created = Product.objects.get_or_create(
                normalized_code=normalize_code(code),
                defaults={'code': code, 'name': name, 'price': Decimal(price)},
            )
            created_count += created
            if not created and instance.name != name:
                instance.name = name
                instance.save(update_fields=['name'])
                renamed_count += 1
        self.stdout.write(
            f'Created {created_count} demo products; refreshed {renamed_count} names; '
            'existing prices were preserved.'
        )
