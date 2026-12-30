from django.core.management.base import BaseCommand

from ...services.excel_prices import recover_interrupted_imports


class Command(BaseCommand):
    help = 'Mark pending imports older than one hour as failed without applying them.'

    def handle(self, *args, **options):
        self.stdout.write(f'Recovered {recover_interrupted_imports()} interrupted imports.')
