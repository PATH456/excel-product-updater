from decimal import Decimal

from django.core.management.base import BaseCommand

from ...codes import normalize_code
from ...models import Product

DEMO_PRODUCTS = [
    ('DEMO-TV100-A', 'Demo television', '399.00'),
    ('DEMO-TV100-A2', 'Demo television plus', '499.00'),
    ('00123', 'Demo leading-zero accessory', '19.00'),
    ('DEMO-FAN20', 'Demo fan', '59.00'),
]


class Command(BaseCommand):
    help = 'Create synthetic demo products, preserving existing prices on repeated runs.'

    def handle(self, *args, **options):
        created_count = 0
        for code, name, price in DEMO_PRODUCTS:
            _, created = Product.objects.get_or_create(
                normalized_code=normalize_code(code),
                defaults={'code': code, 'name': name, 'price': Decimal(price)},
            )
            created_count += created
        self.stdout.write(f'Created {created_count} demo products; existing products were preserved.')
