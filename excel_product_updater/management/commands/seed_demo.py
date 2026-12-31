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
    help = 'Create 100 real catalog products, preserving existing products on repeated runs.'

    def handle(self, *args, **options):
        created_count = 0
        for product in DEMO_PRODUCTS:
            code, name, price = product['code'], product['name'], product['price']
            _, created = Product.objects.get_or_create(
                normalized_code=normalize_code(code),
                defaults={'code': code, 'name': name, 'price': Decimal(price)},
            )
            created_count += created
        self.stdout.write(f'Created {created_count} demo products; existing products were preserved.')
